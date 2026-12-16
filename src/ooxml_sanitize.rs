use std::collections::{BTreeMap, BTreeSet};
use std::io::{Cursor, Read, Write};

use anyhow::Result;
use serde::Serialize;
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

use crate::address::{format_a1, parse_a1_coords};

fn parse_a1(token: &str) -> Option<(u32, u32)> {
    parse_a1_coords(token).ok()
}
use crate::xml_patch::map_sheet_names_to_paths;

#[derive(Debug, Clone, Serialize)]
pub struct PreflightDefect {
    pub kind: String,
    pub severity: String,
    pub sheet: String,
    pub location: String,
    pub count: usize,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub char_offset: Option<usize>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub formula: Option<String>,
    pub message: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub suggestion: Option<String>,
}

#[derive(Debug, Clone, Serialize)]
pub struct AutoHealNote {
    pub kind: String,
    pub sheet: String,
    pub count: usize,
    pub detail: String,
}

#[derive(Debug, Clone)]
pub struct PreflightResult {
    /// Bytes ready to hand to formualizer (identical to input when nothing needed rewriting).
    pub normalized_bytes: Vec<u8>,
    /// True if any worksheet/metadata entry was normalized in memory.
    #[allow(dead_code)]
    pub was_modified: bool,
    /// Writer reported in `docProps/app.xml` `<Application>` (e.g. "Microsoft Excel", "LibreOffice/24.2").
    pub stored_by: Option<String>,
    /// Harmless Excel-valid OOXML auto-heals applied automatically (F1 cm, F2 stale dimension, F5 ROW(INDIRECT)).
    pub auto_heals: Vec<AutoHealNote>,
    /// Blocking malformations found in the workbook (F3 duplicate/non-increasing rows, F4 unbalanced formulas).
    pub defects: Vec<PreflightDefect>,
    /// Individual malformed formula cells `(sheet, row_1based, col_1based)` excluded under `--lenient`.
    pub excluded_unparseable_cells: BTreeSet<(String, u32, u32)>,
    /// Original `<f ...>...</f>` markup for cells whose `ROW(INDIRECT(...))` was rewritten to `SEQUENCE(...)`
    /// in memory for evaluation, so disk output preserves the exact original Excel formula text.
    pub original_indirect_formulas: BTreeMap<(String, String), String>,
    /// Original `<c ...>...</c>` markup for unparseable cells stripped in lenient mode so disk output
    /// does not destroy the original cells if desired.
    pub original_unparseable_cells: BTreeMap<(String, String), String>,
    /// Elapsed preflight time in ms.
    pub elapsed_ms: f64,
}

impl PreflightResult {
    pub fn has_blocking_defects(&self) -> bool {
        !self.defects.is_empty()
    }

    /// Format ALL blocking defects into one actionable multi-line error message (zero edit-and-retry loops).
    pub fn format_blocking_error(&self) -> String {
        let mut lines = Vec::new();
        lines.push(format!(
            "Workbook has {} blocking OOXML/formula defect group(s) (re-run with `--lenient` to keep last duplicate rows and preserve cached values on unparseable formulas):",
            self.defects.len()
        ));
        for (i, d) in self.defects.iter().enumerate() {
            let mut line = format!(
                "  {}. [{}] {} {} ({} occurrence(s)): {}",
                i + 1,
                d.kind,
                d.sheet,
                d.location,
                d.count,
                d.message
            );
            if let Some(off) = d.char_offset {
                line.push_str(&format!(" [char offset {off}]"));
            }
            if let Some(ref f) = d.formula {
                let preview = if f.chars().count() > 140 {
                    let s: String = f.chars().take(137).collect();
                    format!("{s}...")
                } else {
                    f.clone()
                };
                line.push_str(&format!("\n     formula: \"{preview}\""));
            }
            if let Some(ref sug) = d.suggestion {
                line.push_str(&format!("\n     fix: {sug}"));
            }
            lines.push(line);
        }
        lines.join("\n")
    }
}

/// Fast single-pass OOXML preflight, auto-healer (F1, F2, F5), and optional lenient repair (F3, F4).
pub fn preflight_and_normalize_xlsx(xlsx_bytes: &[u8], lenient: bool) -> Result<PreflightResult> {
    let t0 = std::time::Instant::now();
    let mut archive = ZipArchive::new(Cursor::new(xlsx_bytes))?;
    let stored_by = extract_stored_by(&mut archive);
    let sheet_paths = map_sheet_names_to_paths(&mut archive)?;

    // Invert to zip_path -> sheet_name for single-pass lookup
    let mut path_to_sheet: BTreeMap<String, String> = BTreeMap::new();
    for (sheet, path) in &sheet_paths {
        path_to_sheet.insert(path.clone(), sheet.clone());
    }

    let mut auto_heals: Vec<AutoHealNote> = Vec::new();
    let mut defects: Vec<PreflightDefect> = Vec::new();
    let mut excluded_unparseable_cells: BTreeSet<(String, u32, u32)> = BTreeSet::new();
    let mut original_indirect_formulas: BTreeMap<(String, String), String> = BTreeMap::new();
    let mut original_unparseable_cells: BTreeMap<(String, String), String> = BTreeMap::new();

    let mut modified_entries: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    let mut any_cm_remaining = false;
    let mut metadata_path: Option<String> = None;
    let mut metadata_needs_uri_fix = false;
    let mut metadata_fixed_bytes: Option<Vec<u8>> = None;

    for i in 0..archive.len() {
        let mut entry = archive.by_index(i)?;
        let name = entry.name().to_string();

        if name == "xl/metadata.xml" {
            metadata_path = Some(name.clone());
            let mut s = String::new();
            if entry.read_to_string(&mut s).is_ok() {
                // formualizer 0.17.1 expects lowercase XLDAPR GUID URI
                let lower_guid = "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}";
                let upper_guid = "{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}";
                if s.contains(upper_guid) {
                    let fixed = s.replace(upper_guid, lower_guid);
                    metadata_needs_uri_fix = true;
                    metadata_fixed_bytes = Some(fixed.into_bytes());
                }
            }
            continue;
        }

        let Some(sheet_name) = path_to_sheet.get(&name).cloned() else {
            continue;
        };

        let mut xml = String::new();
        entry.read_to_string(&mut xml)?;

        let sheet_res = process_worksheet_xml(&sheet_name, &xml, lenient);
        if sheet_res.any_cm_remaining {
            any_cm_remaining = true;
        }
        auto_heals.extend(sheet_res.auto_heals);
        defects.extend(sheet_res.defects);
        excluded_unparseable_cells.extend(sheet_res.excluded_unparseable);
        for (a1, orig_f) in sheet_res.original_indirect_formulas {
            original_indirect_formulas.insert((sheet_name.clone(), a1), orig_f);
        }
        for (a1, orig_c) in sheet_res.original_unparseable_cells {
            original_unparseable_cells.insert((sheet_name.clone(), a1), orig_c);
        }
        if let Some(new_xml) = sheet_res.rewritten_xml {
            modified_entries.insert(name, new_xml.into_bytes());
        }
    }

    // If xl/metadata.xml had uppercase GUID, normalize it; if no cells reference cm anymore and
    // metadata exists with non-standard extensions, keep normalized metadata cleanly.
    if metadata_needs_uri_fix
        && let (Some(mp), Some(bytes)) = (metadata_path.as_ref(), metadata_fixed_bytes)
    {
        modified_entries.insert(mp.clone(), bytes);
    }
    let _ = any_cm_remaining;

    let was_modified = !modified_entries.is_empty();
    let normalized_bytes = if !was_modified {
        xlsx_bytes.to_vec()
    } else {
        rebuild_zip_with_overrides(xlsx_bytes, &modified_entries)?
    };

    Ok(PreflightResult {
        normalized_bytes,
        was_modified,
        stored_by,
        auto_heals,
        defects,
        excluded_unparseable_cells,
        original_indirect_formulas,
        original_unparseable_cells,
        elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
    })
}

/// After formualizer writes recalculated `.xlsx` bytes to disk, restore the exact original
/// `<f ...>...</f>` markup for cells whose `ROW(INDIRECT(...))` was rewritten to `SEQUENCE(...)`
/// in memory (keeping the newly evaluated `<v>...</v>` cache!), so the user's Excel formulas are
/// 100% untouched on disk.
pub fn restore_original_formulas_lossless(
    xlsx_bytes: &[u8],
    original_indirect_formulas: &BTreeMap<(String, String), String>,
    original_unparseable_cells: &BTreeMap<(String, String), String>,
) -> Result<Vec<u8>> {
    if original_indirect_formulas.is_empty() && original_unparseable_cells.is_empty() {
        return Ok(xlsx_bytes.to_vec());
    }

    let mut archive = ZipArchive::new(Cursor::new(xlsx_bytes))?;
    let sheet_paths = map_sheet_names_to_paths(&mut archive)?;

    let mut indirect_by_path: BTreeMap<String, BTreeMap<String, String>> = BTreeMap::new();
    for ((sheet, a1), orig_f) in original_indirect_formulas {
        if let Some(p) = sheet_paths.get(sheet) {
            indirect_by_path
                .entry(p.clone())
                .or_default()
                .insert(a1.clone(), orig_f.clone());
        }
    }

    let mut unparseable_by_path: BTreeMap<String, BTreeMap<String, String>> = BTreeMap::new();
    for ((sheet, a1), orig_c) in original_unparseable_cells {
        if let Some(p) = sheet_paths.get(sheet) {
            unparseable_by_path
                .entry(p.clone())
                .or_default()
                .insert(a1.clone(), orig_c.clone());
        }
    }

    let mut overrides: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    for i in 0..archive.len() {
        let mut entry = archive.by_index(i)?;
        let name = entry.name().to_string();
        let ind_map = indirect_by_path.get(&name);
        let unp_map = unparseable_by_path.get(&name);
        if ind_map.is_none() && unp_map.is_none() {
            continue;
        }
        let mut xml = String::new();
        entry.read_to_string(&mut xml)?;
        let restored = restore_cells_in_sheet_xml(&xml, ind_map, unp_map);
        overrides.insert(name, restored.into_bytes());
    }

    if overrides.is_empty() {
        return Ok(xlsx_bytes.to_vec());
    }
    rebuild_zip_with_overrides(xlsx_bytes, &overrides)
}

fn restore_cells_in_sheet_xml(
    xml: &str,
    indirect_map: Option<&BTreeMap<String, String>>,
    unparseable_map: Option<&BTreeMap<String, String>>,
) -> String {
    let mut out = String::with_capacity(xml.len() + 1024);
    let mut pos = 0usize;

    while let Some(rel) = xml[pos..].find("<c ") {
        let start = pos + rel;
        out.push_str(&xml[pos..start]);

        // Handle self-closing <c .../> vs <c ...>...</c>
        let Some(gt_rel) = xml[start..].find('>') else {
            out.push_str(&xml[start..]);
            return out;
        };
        let open_end = start + gt_rel;
        if xml.as_bytes()[open_end.saturating_sub(1)] == b'/' {
            let cell_xml = &xml[start..=open_end];
            if let Some(a1) = extract_attr(&xml[start..open_end], "r")
                && let Some(orig_c) = unparseable_map.and_then(|m| m.get(&a1))
            {
                out.push_str(orig_c);
            } else {
                out.push_str(cell_xml);
            }
            pos = open_end + 1;
            continue;
        }

        let Some(close_rel) = xml[open_end + 1..].find("</c>") else {
            out.push_str(&xml[start..]);
            return out;
        };
        let end = open_end + 1 + close_rel + 4;
        let cell_xml = &xml[start..end];
        let open_tag = &xml[start..open_end];

        if let Some(a1) = extract_attr(open_tag, "r") {
            if let Some(orig_c) = unparseable_map.and_then(|m| m.get(&a1)) {
                out.push_str(orig_c);
                pos = end;
                continue;
            }
            if let Some(orig_f) = indirect_map.and_then(|m| m.get(&a1))
                && let Some(f_start_rel) = cell_xml.find("<f")
                && let Some(f_end_rel) = cell_xml[f_start_rel..].find("</f>")
            {
                let f_start = f_start_rel;
                let f_end = f_start_rel + f_end_rel + 4;
                out.push_str(&cell_xml[..f_start]);
                out.push_str(orig_f);
                out.push_str(&cell_xml[f_end..]);
                pos = end;
                continue;
            }
        }
        out.push_str(cell_xml);
        pos = end;
    }

    if pos < xml.len() {
        out.push_str(&xml[pos..]);
    }
    out
}

fn rebuild_zip_with_overrides(
    xlsx_bytes: &[u8],
    overrides: &BTreeMap<String, Vec<u8>>,
) -> Result<Vec<u8>> {
    let mut archive = ZipArchive::new(Cursor::new(xlsx_bytes))?;
    let mut out_buf = Vec::with_capacity(xlsx_bytes.len() + 4096);
    {
        let mut writer = ZipWriter::new(Cursor::new(&mut out_buf));
        let opts = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
        for i in 0..archive.len() {
            let file = archive.by_index(i)?;
            let name = file.name().to_string();
            if let Some(new_bytes) = overrides.get(&name) {
                writer.start_file(&name, opts)?;
                writer.write_all(new_bytes)?;
            } else {
                writer.raw_copy_file(file)?;
            }
        }
        writer.finish()?;
    }
    Ok(out_buf)
}

fn extract_stored_by(archive: &mut ZipArchive<Cursor<&[u8]>>) -> Option<String> {
    let mut f = archive.by_name("docProps/app.xml").ok()?;
    let mut s = String::new();
    f.read_to_string(&mut s).ok()?;
    let app = extract_xml_tag_text(&s, "Application");
    let ver = extract_xml_tag_text(&s, "AppVersion");
    match (app, ver) {
        (Some(a), Some(v)) if !a.is_empty() && !v.is_empty() && !a.contains(&v) => {
            Some(format!("{a} ({v})"))
        }
        (Some(a), _) if !a.is_empty() => Some(a),
        _ => None,
    }
}

fn extract_xml_tag_text(xml: &str, tag: &str) -> Option<String> {
    let open = format!("<{tag}");
    let start_idx = xml.find(&open)?;
    let after_open = xml[start_idx..].find('>')? + start_idx + 1;
    let close = format!("</{tag}>");
    let end_idx = xml[after_open..].find(&close)? + after_open;
    Some(unescape_xml(xml[after_open..end_idx].trim()))
}

struct SheetProcessResult {
    rewritten_xml: Option<String>,
    any_cm_remaining: bool,
    auto_heals: Vec<AutoHealNote>,
    defects: Vec<PreflightDefect>,
    excluded_unparseable: BTreeSet<(String, u32, u32)>,
    original_indirect_formulas: BTreeMap<String, String>,
    original_unparseable_cells: BTreeMap<String, String>,
}

struct RowBlock<'a> {
    row_num: u32,
    xml: &'a str,
}

fn process_worksheet_xml(sheet_name: &str, xml: &str, lenient: bool) -> SheetProcessResult {
    let mut auto_heals = Vec::new();
    let mut defects = Vec::new();
    let mut excluded_unparseable = BTreeSet::new();
    let mut original_indirect_formulas = BTreeMap::new();
    let mut original_unparseable_cells = BTreeMap::new();
    let mut any_cm_remaining = false;

    let Some(sd_open_start) = xml.find("<sheetData") else {
        return SheetProcessResult {
            rewritten_xml: None,
            any_cm_remaining: false,
            auto_heals,
            defects,
            excluded_unparseable,
            original_indirect_formulas,
            original_unparseable_cells,
        };
    };
    let Some(sd_open_gt_rel) = xml[sd_open_start..].find('>') else {
        return SheetProcessResult {
            rewritten_xml: None,
            any_cm_remaining: false,
            auto_heals,
            defects,
            excluded_unparseable,
            original_indirect_formulas,
            original_unparseable_cells,
        };
    };
    let sd_open_gt = sd_open_start + sd_open_gt_rel;
    if xml.as_bytes()[sd_open_gt.saturating_sub(1)] == b'/' {
        // Empty <sheetData/>
        return SheetProcessResult {
            rewritten_xml: None,
            any_cm_remaining: false,
            auto_heals,
            defects,
            excluded_unparseable,
            original_indirect_formulas,
            original_unparseable_cells,
        };
    }
    let Some(sd_close_rel) = xml[sd_open_gt + 1..].find("</sheetData>") else {
        return SheetProcessResult {
            rewritten_xml: None,
            any_cm_remaining: false,
            auto_heals,
            defects,
            excluded_unparseable,
            original_indirect_formulas,
            original_unparseable_cells,
        };
    };
    let sd_inner_start = sd_open_gt + 1;
    let sd_inner_end = sd_inner_start + sd_close_rel;
    let sd_inner = &xml[sd_inner_start..sd_inner_end];

    // Parse declared <dimension ref="..."/>
    let dim_span = find_dimension_span(&xml[..sd_open_start]);
    let declared_rect = dim_span.as_ref().and_then(|(_, _, ref_str)| parse_dim_rect(ref_str));

    // Step 1: Extract <row ...> blocks & detect duplicate/non-increasing row numbers (F3)
    let mut rows: Vec<RowBlock<'_>> = Vec::new();
    let mut seen_rows: BTreeMap<u32, usize> = BTreeMap::new();
    let mut dup_row_counts: BTreeMap<u32, usize> = BTreeMap::new();
    let mut out_of_order_count = 0usize;
    let mut first_out_of_order_row: Option<u32> = None;
    let mut last_row_num = 0u32;

    let mut rpos = 0usize;
    while let Some(rel) = sd_inner[rpos..].find("<row") {
        let rstart = rpos + rel;
        let next_ch = sd_inner.as_bytes().get(rstart + 4).copied().unwrap_or(0);
        if next_ch != b' ' && next_ch != b'>' && next_ch != b'/' {
            rpos = rstart + 4;
            continue;
        }
        let Some(rgt_rel) = sd_inner[rstart..].find('>') else {
            break;
        };
        let rgt = rstart + rgt_rel;
        let rend = if sd_inner.as_bytes()[rgt.saturating_sub(1)] == b'/' {
            rgt + 1
        } else if let Some(rc_rel) = sd_inner[rgt + 1..].find("</row>") {
            rgt + 1 + rc_rel + 6
        } else {
            break;
        };
        let row_xml = &sd_inner[rstart..rend];
        let row_num = extract_attr(&sd_inner[rstart..rgt], "r")
            .and_then(|s| s.parse::<u32>().ok())
            .unwrap_or(last_row_num + 1);

        if let Some(prev_count) = seen_rows.get_mut(&row_num) {
            *prev_count += 1;
            *dup_row_counts.entry(row_num).or_insert(0) += 1;
        } else {
            seen_rows.insert(row_num, 1);
            if row_num < last_row_num {
                out_of_order_count += 1;
                if first_out_of_order_row.is_none() {
                    first_out_of_order_row = Some(row_num);
                }
            }
        }
        last_row_num = row_num;
        rows.push(RowBlock {
            row_num,
            xml: row_xml,
        });
        rpos = rend;
    }

    let has_row_order_defect = !dup_row_counts.is_empty() || out_of_order_count > 0;
    if !dup_row_counts.is_empty() {
        let total_dups: usize = dup_row_counts.values().sum();
        let sample_rows: Vec<String> = dup_row_counts
            .keys()
            .take(5)
            .map(|r| format!("row {r}"))
            .collect();
        let loc = if dup_row_counts.len() == 1 {
            sample_rows[0].clone()
        } else {
            format!("{} (+{} more)", sample_rows.join(", "), dup_row_counts.len().saturating_sub(5))
        };
        defects.push(PreflightDefect {
            kind: "duplicate_row".into(),
            severity: "error".into(),
            sheet: sheet_name.to_string(),
            location: loc,
            count: total_dups,
            char_offset: None,
            formula: None,
            message: format!(
                "duplicate <row> element(s) in worksheet '{}' ({} extra row block(s))",
                sheet_name, total_dups
            ),
            suggestion: Some(
                "Use `--lenient` to keep the last occurrence of each duplicate row (matching LibreOffice/openpyxl)."
                    .into(),
            ),
        });
    } else if out_of_order_count > 0 {
        defects.push(PreflightDefect {
            kind: "non_increasing_row".into(),
            severity: "error".into(),
            sheet: sheet_name.to_string(),
            location: format!("row {}", first_out_of_order_row.unwrap_or(0)),
            count: out_of_order_count,
            char_offset: None,
            formula: None,
            message: format!(
                "non-increasing <row> order in worksheet '{}' ({} out-of-order row(s))",
                sheet_name, out_of_order_count
            ),
            suggestion: Some("Use `--lenient` to sort worksheet rows monotonically by row index.".into()),
        });
    }

    // If lenient & row order/duplicate defect: keep LAST occurrence of each row_num in ascending order
    let effective_rows: Vec<&str> = if lenient && has_row_order_defect {
        let mut by_row: BTreeMap<u32, &str> = BTreeMap::new();
        for rb in &rows {
            by_row.insert(rb.row_num, rb.xml);
        }
        by_row.into_values().collect()
    } else {
        rows.iter().map(|rb| rb.xml).collect()
    };

    // Step 2: Scan cells in effective rows for F1 (cm), F2 (bounds), F4 (unbalanced formula), F5 (ROW(INDIRECT))
    let mut min_r = u32::MAX;
    let mut max_r = 0u32;
    let mut min_c = u32::MAX;
    let mut max_c = 0u32;
    let mut oob_cells = 0usize;

    let mut cm_fixed_count = 0usize;
    let mut indirect_rewritten_count = 0usize;

    let mut bad_formula_count = 0usize;
    let mut first_bad_formula: Option<(String, usize, String, Option<usize>, String)> = None;

    let mut sheet_data_changed = lenient && has_row_order_defect;
    let mut rebuilt_rows: Vec<String> = Vec::new();
    let mut need_row_rebuild = sheet_data_changed;

    // Fast path check: scan cells directly; only allocate rebuilt row strings when a row actually mutates
    for (idx, row_xml) in effective_rows.iter().enumerate() {
        let mut row_mutated = false;
        let mut new_row = String::new();
        let mut last_copy = 0usize;
        let mut cpos = 0usize;

        while let Some(crel) = row_xml[cpos..].find("<c ") {
            let cstart = cpos + crel;
            let Some(cgt_rel) = row_xml[cstart..].find('>') else {
                break;
            };
            let cgt = cstart + cgt_rel;
            let self_closing = row_xml.as_bytes()[cgt.saturating_sub(1)] == b'/';
            let cend = if self_closing {
                cgt + 1
            } else if let Some(cc_rel) = row_xml[cgt + 1..].find("</c>") {
                cgt + 1 + cc_rel + 4
            } else {
                break;
            };

            let cell_xml = &row_xml[cstart..cend];
            let open_tag = &row_xml[cstart..cgt];

            // Bounds check for F2
            let cell_a1 = extract_attr(open_tag, "r");
            let cell_coords = cell_a1.as_deref().and_then(parse_a1);
            if let Some((r, c)) = cell_coords {
                min_r = min_r.min(r);
                max_r = max_r.max(r);
                min_c = min_c.min(c);
                max_c = max_c.max(c);
                if let Some((dr1, dc1, dr2, dc2)) = declared_rect
                    && (r < dr1 || r > dr2 || c < dc1 || c > dc2)
                {
                    oob_cells += 1;
                }
            }

            let has_cm = open_tag.contains(" cm=\"");
            let has_f = !self_closing && cell_xml.contains("<f");

            let mut replacement_cell: Option<String> = None;

            if has_f {
                if let Some((f_start, f_open_end, f_close_start, f_end)) = find_f_element(cell_xml)
                {
                    let f_open = &cell_xml[f_start..f_open_end];
                    let f_inner_raw = &cell_xml[f_open_end + 1..f_close_start];
                    let f_inner = unescape_xml(f_inner_raw);
                    let f_is_array = f_open.contains(" t=\"array\"");
                    let f_ref = extract_attr(f_open, "ref");
                    let is_single_cell_array = f_is_array
                        && match (&f_ref, &cell_a1) {
                            (Some(rf), _) => is_single_cell_ref(rf),
                            (None, _) => true,
                        };

                    // F4: Syntax balance check on non-empty formulas
                    if !f_inner.trim().is_empty()
                        && let Some(err) = check_formula_balance(&f_inner)
                    {
                        bad_formula_count += 1;
                        if let Some((r, c)) = cell_coords {
                            excluded_unparseable.insert((sheet_name.to_string(), r, c));
                        }
                        if first_bad_formula.is_none() {
                            let a1_label = cell_a1.clone().unwrap_or_else(|| "?".into());
                            first_bad_formula = Some((
                                a1_label,
                                err.char_offset,
                                f_inner.clone(),
                                err.missing_close_parens,
                                err.message,
                            ));
                        }
                        if lenient {
                            // Preserve cached <v>, drop broken <f>...</f> in memory
                            if let Some(ref a1) = cell_a1 {
                                original_unparseable_cells
                                    .insert(a1.clone(), cell_xml.to_string());
                            }
                            let clean_open = strip_attr(open_tag, "cm");
                            let open_len = open_tag.len();
                            let before_f = &cell_xml[open_len..f_start];
                            let after_f = &cell_xml[f_end..];
                            replacement_cell = Some(format!("{clean_open}{before_f}{after_f}"));
                        }
                    } else {
                        // Valid syntax! Check F1 (cm on legacy/non-spill cell) and F5 (ROW(INDIRECT))
                        let strip_cm_here = has_cm && (!f_is_array || is_single_cell_array);
                        if has_cm && !strip_cm_here {
                            any_cm_remaining = true;
                        }

                        let rewritten_f_text = rewrite_row_indirect_to_sequence(&f_inner);
                        if strip_cm_here || rewritten_f_text.is_some() {
                            if strip_cm_here {
                                cm_fixed_count += 1;
                            }
                            let new_open = if strip_cm_here {
                                strip_attr(open_tag, "cm")
                            } else {
                                open_tag.to_string()
                            };

                            let new_f_elem = if let Some(ref seq_f) = rewritten_f_text {
                                indirect_rewritten_count += 1;
                                if let Some(ref a1) = cell_a1 {
                                    original_indirect_formulas
                                        .insert(a1.clone(), cell_xml[f_start..f_end].to_string());
                                }
                                format!("{f_open}>{}</f>", escape_xml_text(seq_f))
                            } else {
                                // Keep `<f t="array" ref="B2" ...>` intact so array semantics
                                // (e.g. SUM(A1:A3*2) = 12 instead of implicit intersection 4) are preserved!
                                cell_xml[f_start..f_end].to_string()
                            };

                            let open_len = open_tag.len();
                            let before_f = &cell_xml[open_len..f_start];
                            let after_f = &cell_xml[f_end..];
                            replacement_cell =
                                Some(format!("{new_open}{before_f}{new_f_elem}{after_f}"));
                        }
                    }
                }
            } else if has_cm {
                // Non-formula cell carrying stale cm="..." (also triggers F1!)
                cm_fixed_count += 1;
                let clean_open = strip_attr(open_tag, "cm");
                let tail = &cell_xml[open_tag.len()..];
                replacement_cell = Some(format!("{clean_open}{tail}"));
            }

            if let Some(repl) = replacement_cell {
                if !row_mutated {
                    row_mutated = true;
                    new_row.reserve(row_xml.len() + 64);
                }
                new_row.push_str(&row_xml[last_copy..cstart]);
                new_row.push_str(&repl);
                last_copy = cend;
            }
            cpos = cend;
        }

        if row_mutated {
            new_row.push_str(&row_xml[last_copy..]);
            if !need_row_rebuild {
                need_row_rebuild = true;
                rebuilt_rows = effective_rows[..idx]
                    .iter()
                    .map(|s| (*s).to_string())
                    .collect();
            }
            rebuilt_rows.push(new_row);
            sheet_data_changed = true;
        } else if need_row_rebuild {
            rebuilt_rows.push((*row_xml).to_string());
        }
    }

    if bad_formula_count > 0
        && let Some((a1, char_off, formula, missing_n, msg)) = first_bad_formula
    {
        let suggestion = if let Some(n) = missing_n {
            Some(format!(
                "Append {n} closing parenthesis{} '{}' — or run with `--lenient` to keep cached values and exclude broken formulas from recalculation.",
                if n == 1 { "" } else { "es" },
                ")".repeat(n)
            ))
        } else {
            Some(
                "Run with `--lenient` to preserve cached values and exclude unparseable formulas from recalculation."
                    .into(),
            )
        };
        defects.push(PreflightDefect {
            kind: "unparseable_formula".into(),
            severity: "error".into(),
            sheet: sheet_name.to_string(),
            location: format!("{}!{}", sheet_name, a1),
            count: bad_formula_count,
            char_offset: Some(char_off),
            formula: Some(formula),
            message: format!(
                "{msg} ({} unparseable formula cell(s) in '{}', first at {})",
                bad_formula_count, sheet_name, a1
            ),
            suggestion,
        });
    }

    if cm_fixed_count > 0 {
        auto_heals.push(AutoHealNote {
            kind: "legacy_array_cm".into(),
            sheet: sheet_name.to_string(),
            count: cm_fixed_count,
            detail: format!(
                "normalized {} legacy-array / non-dynamic-array cell(s) with cm attribute",
                cm_fixed_count
            ),
        });
    }

    if indirect_rewritten_count > 0 {
        auto_heals.push(AutoHealNote {
            kind: "row_indirect_sequence".into(),
            sheet: sheet_name.to_string(),
            count: indirect_rewritten_count,
            detail: format!(
                "lowered {} ROW(INDIRECT(a:b)) formula(s) to non-volatile SEQUENCE() for evaluation (original <f> preserved on disk)",
                indirect_rewritten_count
            ),
        });
    }

    // F2: Expand stale <dimension ref="..."/> if ANY cell lies outside it
    let new_dim_str = if oob_cells > 0 && max_r > 0 && max_c > 0 {
        let (r1, c1, r2, c2) = if let Some((dr1, dc1, dr2, dc2)) = declared_rect {
            (dr1.min(min_r), dc1.min(min_c), dr2.max(max_r), dc2.max(max_c))
        } else {
            (min_r, min_c, max_r, max_c)
        };
        let expanded = format!("{}:{}", format_a1(r1, c1), format_a1(r2, c2));
        let old_ref = dim_span
            .as_ref()
            .map(|(_, _, r)| r.as_str())
            .unwrap_or("?");
        auto_heals.push(AutoHealNote {
            kind: "stale_dimension".into(),
            sheet: sheet_name.to_string(),
            count: oob_cells,
            detail: format!(
                "expanded stale <dimension ref=\"{}\"/> -> \"{}\" ({} cell(s) outside declared bounds)",
                old_ref, expanded, oob_cells
            ),
        });
        Some(expanded)
    } else {
        None
    };

    let rewritten_xml = if !sheet_data_changed && new_dim_str.is_none() {
        None
    } else {
        let mut out = String::with_capacity(xml.len() + 256);
        if let (Some((ds, de, _)), Some(new_ref)) = (&dim_span, &new_dim_str) {
            out.push_str(&xml[..*ds]);
            out.push_str(&format!("<dimension ref=\"{new_ref}\"/>"));
            out.push_str(&xml[*de..sd_inner_start]);
        } else {
            out.push_str(&xml[..sd_inner_start]);
        }
        if sheet_data_changed {
            if need_row_rebuild {
                for r in &rebuilt_rows {
                    out.push_str(r);
                }
            } else {
                for r in &effective_rows {
                    out.push_str(r);
                }
            }
        } else {
            out.push_str(sd_inner);
        }
        out.push_str(&xml[sd_inner_end..]);
        Some(out)
    };

    SheetProcessResult {
        rewritten_xml,
        any_cm_remaining,
        auto_heals,
        defects,
        excluded_unparseable,
        original_indirect_formulas,
        original_unparseable_cells,
    }
}

struct FormulaBalanceError {
    char_offset: usize,
    missing_close_parens: Option<usize>,
    message: String,
}

/// Fast lexical balance checker reporting **1-based UTF-8 character offset** (never byte offset).
fn check_formula_balance(formula: &str) -> Option<FormulaBalanceError> {
    let mut in_double_quote = false;
    let mut in_single_quote = false;
    let mut paren_stack: Vec<usize> = Vec::new();
    let mut bracket_stack: Vec<usize> = Vec::new();
    let mut brace_stack: Vec<usize> = Vec::new();

    let chars: Vec<char> = formula.chars().collect();
    let mut i = 0usize;
    while i < chars.len() {
        let ch = chars[i];
        let pos1 = i + 1; // 1-based UTF-8 character offset
        if in_double_quote {
            if ch == '"' {
                if i + 1 < chars.len() && chars[i + 1] == '"' {
                    i += 2; // escaped ""
                    continue;
                }
                in_double_quote = false;
            }
            i += 1;
            continue;
        }
        if in_single_quote {
            if ch == '\'' {
                if i + 1 < chars.len() && chars[i + 1] == '\'' {
                    i += 2; // escaped ''
                    continue;
                }
                in_single_quote = false;
            }
            i += 1;
            continue;
        }
        match ch {
            '"' => in_double_quote = true,
            '\'' => in_single_quote = true,
            '(' => paren_stack.push(pos1),
            ')' => {
                if paren_stack.pop().is_none() {
                    return Some(FormulaBalanceError {
                        char_offset: pos1,
                        missing_close_parens: None,
                        message: format!("Unmatched closing parenthesis ')' at character {pos1}"),
                    });
                }
            }
            '[' => bracket_stack.push(pos1),
            ']' => {
                if bracket_stack.pop().is_none() {
                    return Some(FormulaBalanceError {
                        char_offset: pos1,
                        missing_close_parens: None,
                        message: format!("Unmatched closing bracket ']' at character {pos1}"),
                    });
                }
            }
            '{' => brace_stack.push(pos1),
            '}' => {
                if brace_stack.pop().is_none() {
                    return Some(FormulaBalanceError {
                        char_offset: pos1,
                        missing_close_parens: None,
                        message: format!("Unmatched closing brace '}}' at character {pos1}"),
                    });
                }
            }
            _ => {}
        }
        i += 1;
    }

    if in_double_quote {
        return Some(FormulaBalanceError {
            char_offset: chars.len(),
            missing_close_parens: None,
            message: "Unterminated string literal '\"'".into(),
        });
    }
    if !paren_stack.is_empty() && bracket_stack.is_empty() && brace_stack.is_empty() {
        let missing = paren_stack.len();
        return Some(FormulaBalanceError {
            char_offset: chars.len(),
            missing_close_parens: Some(missing),
            message: format!(
                "Unmatched opening parenthesis (missing {missing} closing ')')"
            ),
        });
    }
    if let Some(&pos) = bracket_stack.last() {
        return Some(FormulaBalanceError {
            char_offset: pos,
            missing_close_parens: None,
            message: format!("Unclosed '[' opened at character {pos}"),
        });
    }
    if let Some(&pos) = brace_stack.last() {
        return Some(FormulaBalanceError {
            char_offset: pos,
            missing_close_parens: None,
            message: format!("Unclosed '{{' opened at character {pos}"),
        });
    }
    None
}

/// Lower `ROW(INDIRECT(start&":"&end))` (and `ROW(INDIRECT("1:5"))`) into non-volatile
/// `SEQUENCE(ABS((end)-(start))+1,1,MIN((start),(end)),1)` for evaluation.
///
/// Why: `ROW(INDIRECT(a&":"&b))` with numeric row bounds is purely a row-number sequence
/// `[a, a+1, ..., b]` requiring zero cell reads. Lowering it eliminates `INDIRECT`'s
/// workbook-wide volatile dependency closure (which otherwise exhausts the 400M work-unit cap
/// on 300k-formula models) while keeping the exact original `<f>` formula intact on disk.
pub fn rewrite_row_indirect_to_sequence(formula: &str) -> Option<String> {
    let upper = formula.to_ascii_uppercase();
    if !upper.contains("ROW(") || !upper.contains("INDIRECT(") {
        return None;
    }

    let bytes = formula.as_bytes();
    let ubytes = upper.as_bytes();
    let mut out = String::with_capacity(formula.len() + 32);
    let mut pos = 0usize;
    let mut changed = false;

    while pos < bytes.len() {
        // Look for identifier boundary + "ROW("
        let Some(rel) = upper[pos..].find("ROW(") else {
            out.push_str(&formula[pos..]);
            break;
        };
        let row_start = pos + rel;
        if row_start > 0 && is_ident_char(ubytes[row_start - 1]) {
            out.push_str(&formula[pos..row_start + 4]);
            pos = row_start + 4;
            continue;
        }
        // Find matching ')' for ROW(...)
        let Some(row_close) = find_matching_paren(formula, row_start + 3) else {
            out.push_str(&formula[pos..]);
            break;
        };
        let row_arg = formula[row_start + 4..row_close].trim();
        let row_arg_upper = row_arg.to_ascii_uppercase();
        if row_arg_upper.starts_with("INDIRECT(")
            && row_arg.ends_with(')')
            && find_matching_paren(row_arg, 8) == Some(row_arg.len() - 1)
        {
            let ind_arg = row_arg[9..row_arg.len() - 1].trim();
            if let Some(seq_expr) = lower_indirect_row_range_arg(ind_arg) {
                out.push_str(&formula[pos..row_start]);
                out.push_str(&seq_expr);
                pos = row_close + 1;
                changed = true;
                continue;
            }
        }
        out.push_str(&formula[pos..row_start + 4]);
        pos = row_start + 4;
    }

    if changed { Some(out) } else { None }
}

fn lower_indirect_row_range_arg(arg: &str) -> Option<String> {
    // Case 1: static quoted numeric row range like "1:5" or "46023:46204"
    if arg.starts_with('"') && arg.ends_with('"') && arg.len() >= 5 {
        let inner = &arg[1..arg.len() - 1];
        if !inner.contains('"')
            && let Some((a, b)) = inner.split_once(':')
            && let (Ok(n1), Ok(n2)) = (a.trim().parse::<i64>(), b.trim().parse::<i64>())
            && n1 >= 1
            && n2 >= 1
        {
            let lo = n1.min(n2);
            let count = (n1 - n2).abs() + 1;
            return Some(format!("SEQUENCE({count},1,{lo},1)"));
        }
    }

    // Case 2: concatenation `<lhs> & ":" & <rhs>` (outside parens/quotes)
    let parts = split_top_level_ampersand(arg);
    if parts.len() == 3 && parts[1].trim() == "\":\"" {
        let lhs = parts[0].trim();
        let rhs = parts[2].trim();
        if !lhs.is_empty() && !rhs.is_empty() && !lhs.contains('!') && !rhs.contains('!') {
            return Some(format!(
                "SEQUENCE(ABS(({rhs})-({lhs}))+1,1,MIN(({lhs}),({rhs})),1)"
            ));
        }
        // Cross-sheet cell refs like Inputs!J$3&":"&Inputs!J$4 are ALSO numeric row bounds!
        if !lhs.is_empty() && !rhs.is_empty() {
            return Some(format!(
                "SEQUENCE(ABS(({rhs})-({lhs}))+1,1,MIN(({lhs}),({rhs})),1)"
            ));
        }
    }

    // Case 3: `"1:" & <rhs>` or `<lhs> & ":100"`
    if parts.len() == 2 {
        let p0 = parts[0].trim();
        let p1 = parts[1].trim();
        if p0.starts_with('"') && p0.ends_with(":\"") && p0.len() >= 4 {
            let n1_str = &p0[1..p0.len() - 2];
            if let Ok(n1) = n1_str.trim().parse::<i64>()
                && n1 >= 1
                && !p1.is_empty()
            {
                return Some(format!(
                    "SEQUENCE(ABS(({p1})-{n1})+1,1,MIN({n1},({p1})),1)"
                ));
            }
        }
        if p1.starts_with("\":") && p1.ends_with('"') && p1.len() >= 4 {
            let n2_str = &p1[2..p1.len() - 1];
            if let Ok(n2) = n2_str.trim().parse::<i64>()
                && n2 >= 1
                && !p0.is_empty()
            {
                return Some(format!(
                    "SEQUENCE(ABS({n2}-({p0}))+1,1,MIN(({p0}),{n2}),1)"
                ));
            }
        }
    }

    None
}

fn split_top_level_ampersand(s: &str) -> Vec<&str> {
    let mut parts = Vec::new();
    let mut depth = 0usize;
    let mut in_dq = false;
    let mut in_sq = false;
    let mut start = 0usize;
    let bytes = s.as_bytes();
    let mut i = 0usize;
    while i < bytes.len() {
        let b = bytes[i];
        if in_dq {
            if b == b'"' {
                in_dq = false;
            }
        } else if in_sq {
            if b == b'\'' {
                in_sq = false;
            }
        } else {
            match b {
                b'"' => in_dq = true,
                b'\'' => in_sq = true,
                b'(' | b'[' | b'{' => depth += 1,
                b')' | b']' | b'}' => depth = depth.saturating_sub(1),
                b'&' if depth == 0 => {
                    parts.push(&s[start..i]);
                    start = i + 1;
                }
                _ => {}
            }
        }
        i += 1;
    }
    parts.push(&s[start..]);
    parts
}

fn find_matching_paren(s: &str, open_idx: usize) -> Option<usize> {
    let bytes = s.as_bytes();
    if bytes.get(open_idx) != Some(&b'(') {
        return None;
    }
    let mut depth = 0usize;
    let mut in_dq = false;
    let mut in_sq = false;
    let mut i = open_idx;
    while i < bytes.len() {
        let b = bytes[i];
        if in_dq {
            if b == b'"' {
                in_dq = false;
            }
        } else if in_sq {
            if b == b'\'' {
                in_sq = false;
            }
        } else {
            match b {
                b'"' => in_dq = true,
                b'\'' => in_sq = true,
                b'(' => depth += 1,
                b')' => {
                    depth = depth.saturating_sub(1);
                    if depth == 0 {
                        return Some(i);
                    }
                }
                _ => {}
            }
        }
        i += 1;
    }
    None
}

fn is_ident_char(b: u8) -> bool {
    b.is_ascii_alphanumeric() || b == b'_' || b == b'.'
}

fn find_dimension_span(header_xml: &str) -> Option<(usize, usize, String)> {
    let start = header_xml.find("<dimension ")?;
    let end = header_xml[start..].find('>')? + start + 1;
    let tag = &header_xml[start..end];
    let ref_val = extract_attr(tag, "ref")?;
    Some((start, end, ref_val))
}

fn parse_dim_rect(dim_ref: &str) -> Option<(u32, u32, u32, u32)> {
    if let Some((a, b)) = dim_ref.split_once(':') {
        let (r1, c1) = parse_a1(a)?;
        let (r2, c2) = parse_a1(b)?;
        Some((r1.min(r2), c1.min(c2), r1.max(r2), c1.max(c2)))
    } else {
        let (r, c) = parse_a1(dim_ref)?;
        Some((r, c, r, c))
    }
}

fn is_single_cell_ref(rf: &str) -> bool {
    if let Some((a, b)) = rf.split_once(':') {
        a.eq_ignore_ascii_case(b)
    } else {
        true
    }
}

/// Find `<f ...>...</f>` inside a `<c ...>...</c>` element.
fn find_f_element(cell_xml: &str) -> Option<(usize, usize, usize, usize)> {
    let mut pos = 0usize;
    while let Some(rel) = cell_xml[pos..].find("<f") {
        let start = pos + rel;
        let next = cell_xml.as_bytes().get(start + 2).copied().unwrap_or(0);
        if next == b'>' || next == b' ' {
            let open_end = cell_xml[start..].find('>')? + start;
            if cell_xml.as_bytes()[open_end.saturating_sub(1)] == b'/' {
                return None; // self-closing empty <f .../>
            }
            let close_start = cell_xml[open_end + 1..].find("</f>")? + open_end + 1;
            return Some((start, open_end, close_start, close_start + 4));
        }
        pos = start + 2;
    }
    None
}

fn extract_attr(tag: &str, attr: &str) -> Option<String> {
    let needle = format!(" {attr}=\"");
    let start = tag.find(&needle)? + needle.len();
    let end = tag[start..].find('"')? + start;
    Some(tag[start..end].to_string())
}

fn strip_attr(tag: &str, attr: &str) -> String {
    let needle = format!(" {attr}=\"");
    if let Some(start) = tag.find(&needle)
        && let Some(rel_end) = tag[start + needle.len()..].find('"')
    {
        let end = start + needle.len() + rel_end + 1;
        let mut s = String::with_capacity(tag.len());
        s.push_str(&tag[..start]);
        s.push_str(&tag[end..]);
        return s;
    }
    tag.to_string()
}

fn unescape_xml(s: &str) -> String {
    if !s.contains('&') {
        return s.to_string();
    }
    s.replace("&amp;", "&")
        .replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", "\"")
        .replace("&apos;", "'")
}

fn escape_xml_text(s: &str) -> String {
    s.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_row_indirect_rewrite() {
        assert_eq!(
            rewrite_row_indirect_to_sequence(
                "SUMPRODUCT(--(WEEKDAY(ROW(INDIRECT(J$3&\":\"&J$4)))=2))*$D$178*J20"
            )
            .as_deref(),
            Some("SUMPRODUCT(--(WEEKDAY(SEQUENCE(ABS((J$4)-(J$3))+1,1,MIN((J$3),(J$4)),1))=2))*$D$178*J20")
        );
        assert_eq!(
            rewrite_row_indirect_to_sequence("SUM(ROW(INDIRECT(\"1:5\")))").as_deref(),
            Some("SUM(SEQUENCE(5,1,1,1))")
        );
    }

    #[test]
    fn test_balance_char_offset_non_ascii() {
        // "IF(A1,\"café\",IF(A2,\"b\",IF(A3,\"c\",\"d\"))" -> 39 chars (40 UTF-8 bytes)
        let f = "IF(A1,\"café\",IF(A2,\"b\",IF(A3,\"c\",\"d\"))";
        let err = check_formula_balance(f).expect("should detect missing paren");
        assert_eq!(err.missing_close_parens, Some(1));
        assert_eq!(err.char_offset, f.chars().count());
        assert_ne!(err.char_offset, f.len()); // proves char offset != byte offset!
    }
}
