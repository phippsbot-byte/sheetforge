use std::collections::BTreeMap;
use std::io::{Cursor, Read, Write};
use std::path::{Path, PathBuf};
use std::time::Instant;

use anyhow::{Context, Result, bail};
use formualizer::recalculate_xlsx_bytes;
use serde::Serialize;
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

use crate::address::{col_to_letters, format_a1, letters_to_col, parse_a1_coords};
use crate::engine::workbook_recalc_options;
use crate::xml_patch::{PreservationReceipt, compare_zip_parts, inspect_zip_package};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum StructuralOp {
    InsertRows { at: u32, count: u32 },
    DeleteRows { at: u32, count: u32 },
    InsertCols { at: u32, count: u32 },
    DeleteCols { at: u32, count: u32 },
}

#[derive(Debug, Clone, Serialize)]
pub struct StructuralReport {
    pub input_path: String,
    pub output_path: String,
    pub sheet: String,
    pub operation: String,
    pub at: u32,
    pub count: u32,
    pub cells_shifted: usize,
    pub formulas_rewritten: usize,
    pub formula_cells_recalculated: usize,
    pub cache_cells_changed: usize,
    pub elapsed_ms: f64,
    pub preservation: PreservationReceipt,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum ShiftOutcome {
    Shifted(u32),
    Deleted,
}

fn shift_index(idx: u32, at: u32, count: u32, is_insert: bool) -> ShiftOutcome {
    if is_insert {
        if idx >= at {
            ShiftOutcome::Shifted(idx + count)
        } else {
            ShiftOutcome::Shifted(idx)
        }
    } else if idx >= at && idx < at + count {
        ShiftOutcome::Deleted
    } else if idx >= at + count {
        ShiftOutcome::Shifted(idx - count)
    } else {
        ShiftOutcome::Shifted(idx)
    }
}

fn shift_range_1d(lo: u32, hi: u32, at: u32, count: u32, is_insert: bool) -> Option<(u32, u32)> {
    if is_insert {
        let new_lo = if lo >= at { lo + count } else { lo };
        let new_hi = if hi >= at { hi + count } else { hi };
        Some((new_lo, new_hi))
    } else {
        let del_end = at + count - 1;
        // Entirely deleted
        if lo >= at && hi <= del_end {
            return None;
        }
        // Entirely before deletion
        if hi < at {
            return Some((lo, hi));
        }
        // Entirely after deletion
        if lo > del_end {
            return Some((lo - count, hi - count));
        }
        // Overlaps deletion band
        let new_lo = if lo >= at { at } else { lo };
        let new_hi = if hi <= del_end {
            at.saturating_sub(1)
        } else {
            hi - count
        };
        if new_lo > new_hi || new_hi == 0 {
            None
        } else {
            Some((new_lo, new_hi))
        }
    }
}

#[derive(Debug, Clone)]
struct ParsedSingleRef {
    col_abs: bool,
    col: u32,
    row_abs: bool,
    row: u32,
}

fn parse_single_ref_at(s: &str) -> Option<(ParsedSingleRef, usize)> {
    let bytes = s.as_bytes();
    let mut i = 0;
    let col_abs = if i < bytes.len() && bytes[i] == b'$' {
        i += 1;
        true
    } else {
        false
    };
    let col_start = i;
    while i < bytes.len() && bytes[i].is_ascii_alphabetic() {
        i += 1;
    }
    if i == col_start || i - col_start > 3 {
        return None;
    }
    let col_str = &s[col_start..i];

    let row_abs = if i < bytes.len() && bytes[i] == b'$' {
        i += 1;
        true
    } else {
        false
    };
    let row_start = i;
    while i < bytes.len() && bytes[i].is_ascii_digit() {
        i += 1;
    }
    if i == row_start {
        return None;
    }
    // Reject if followed by alphanumeric, '_', or '(' (function name like LOG10( or identifier)
    if i < bytes.len()
        && (bytes[i].is_ascii_alphanumeric() || bytes[i] == b'_' || bytes[i] == b'(' || bytes[i] == b'.')
    {
        return None;
    }

    let col = letters_to_col(col_str).ok()?;
    if col > 16_384 {
        return None;
    }
    let row: u32 = s[row_start..i].parse().ok()?;
    if row == 0 || row > 1_048_576 {
        return None;
    }
    Some((
        ParsedSingleRef {
            col_abs,
            col,
            row_abs,
            row,
        },
        i,
    ))
}

fn format_single_ref(r: &ParsedSingleRef) -> String {
    format!(
        "{}{}{}{}",
        if r.col_abs { "$" } else { "" },
        col_to_letters(r.col),
        if r.row_abs { "$" } else { "" },
        r.row
    )
}

fn shift_single_ref(r: &ParsedSingleRef, op: StructuralOp) -> Option<ParsedSingleRef> {
    let mut out = r.clone();
    match op {
        StructuralOp::InsertRows { at, count } => match shift_index(out.row, at, count, true) {
            ShiftOutcome::Shifted(nr) => out.row = nr,
            ShiftOutcome::Deleted => return None,
        },
        StructuralOp::DeleteRows { at, count } => match shift_index(out.row, at, count, false) {
            ShiftOutcome::Shifted(nr) => out.row = nr,
            ShiftOutcome::Deleted => return None,
        },
        StructuralOp::InsertCols { at, count } => match shift_index(out.col, at, count, true) {
            ShiftOutcome::Shifted(nc) => out.col = nc,
            ShiftOutcome::Deleted => return None,
        },
        StructuralOp::DeleteCols { at, count } => match shift_index(out.col, at, count, false) {
            ShiftOutcome::Shifted(nc) => out.col = nc,
            ShiftOutcome::Deleted => return None,
        },
    }
    Some(out)
}

fn shift_range_refs(
    a: &ParsedSingleRef,
    b: &ParsedSingleRef,
    op: StructuralOp,
) -> Option<(ParsedSingleRef, ParsedSingleRef)> {
    let mut na = a.clone();
    let mut nb = b.clone();
    match op {
        StructuralOp::InsertRows { at, count } => {
            let (lo, hi) = shift_range_1d(a.row.min(b.row), a.row.max(b.row), at, count, true)?;
            if a.row <= b.row {
                na.row = lo;
                nb.row = hi;
            } else {
                na.row = hi;
                nb.row = lo;
            }
        }
        StructuralOp::DeleteRows { at, count } => {
            let (lo, hi) = shift_range_1d(a.row.min(b.row), a.row.max(b.row), at, count, false)?;
            if a.row <= b.row {
                na.row = lo;
                nb.row = hi;
            } else {
                na.row = hi;
                nb.row = lo;
            }
        }
        StructuralOp::InsertCols { at, count } => {
            let (lo, hi) = shift_range_1d(a.col.min(b.col), a.col.max(b.col), at, count, true)?;
            if a.col <= b.col {
                na.col = lo;
                nb.col = hi;
            } else {
                na.col = hi;
                nb.col = lo;
            }
        }
        StructuralOp::DeleteCols { at, count } => {
            let (lo, hi) = shift_range_1d(a.col.min(b.col), a.col.max(b.col), at, count, false)?;
            if a.col <= b.col {
                na.col = lo;
                nb.col = hi;
            } else {
                na.col = hi;
                nb.col = lo;
            }
        }
    }
    Some((na, nb))
}

/// Rewrite all cell/range references inside an Excel formula that point to `target_sheet`.
pub fn rewrite_formula_refs(
    formula: &str,
    current_sheet: &str,
    target_sheet: &str,
    op: StructuralOp,
) -> (String, bool) {
    let bytes = formula.as_bytes();
    let mut out = String::with_capacity(formula.len() + 16);
    let mut i = 0;
    let mut changed = false;

    while i < bytes.len() {
        // 1. Copy string literals verbatim ("...")
        if bytes[i] == b'"' {
            out.push('"');
            i += 1;
            while i < bytes.len() {
                let ch = bytes[i] as char;
                out.push(ch);
                i += 1;
                if ch == '"' {
                    if i < bytes.len() && bytes[i] == b'"' {
                        out.push('"');
                        i += 1;
                    } else {
                        break;
                    }
                }
            }
            continue;
        }

        // 2. Quoted sheet prefix: 'Sheet Name'!Ref
        if bytes[i] == b'\'' {
            let start = i;
            i += 1;
            let mut sname = String::new();
            let mut found_bang = false;
            while i < bytes.len() {
                if bytes[i] == b'\'' {
                    if i + 1 < bytes.len() && bytes[i + 1] == b'\'' {
                        sname.push('\'');
                        i += 2;
                        continue;
                    }
                    if i + 1 < bytes.len() && bytes[i + 1] == b'!' {
                        i += 2;
                        found_bang = true;
                        break;
                    }
                    i += 1;
                    break;
                }
                sname.push(bytes[i] as char);
                i += 1;
            }
            let prefix = &formula[start..i];
            if found_bang && let Some((rewritten, consumed, did_change)) =
                try_rewrite_ref_token(&formula[i..], sname.eq_ignore_ascii_case(target_sheet), op)
            {
                if rewritten == "#REF!" {
                    out.push_str("#REF!");
                } else {
                    out.push_str(prefix);
                    out.push_str(&rewritten);
                }
                i += consumed;
                changed |= did_change;
                continue;
            }
            out.push_str(prefix);
            continue;
        }

        // 3. Potential unquoted sheet prefix (Sheet1!Ref) or local cell/range ref
        let prev_is_ident = i > 0 && (bytes[i - 1].is_ascii_alphanumeric() || bytes[i - 1] == b'_' || bytes[i - 1] == b'.');
        if !prev_is_ident && (bytes[i].is_ascii_alphabetic() || bytes[i] == b'$' || bytes[i] == b'_') {
            // Check for unquoted sheet prefix ending in '!'
            if bytes[i] != b'$' {
                let mut j = i;
                while j < bytes.len()
                    && (bytes[j].is_ascii_alphanumeric() || bytes[j] == b'_' || bytes[j] == b'.')
                {
                    j += 1;
                }
                if j < bytes.len() && bytes[j] == b'!' {
                    let sname = &formula[i..j];
                    let prefix = &formula[i..=j];
                    let after_bang = j + 1;
                    if let Some((rewritten, consumed, did_change)) = try_rewrite_ref_token(
                        &formula[after_bang..],
                        sname.eq_ignore_ascii_case(target_sheet),
                        op,
                    ) {
                        if rewritten == "#REF!" {
                            out.push_str("#REF!");
                        } else {
                            out.push_str(prefix);
                            out.push_str(&rewritten);
                        }
                        i = after_bang + consumed;
                        changed |= did_change;
                        continue;
                    }
                    out.push_str(prefix);
                    i = after_bang;
                    continue;
                }
            }

            // Unqualified reference (belongs to current_sheet)
            if let Some((rewritten, consumed, did_change)) = try_rewrite_ref_token(
                &formula[i..],
                current_sheet.eq_ignore_ascii_case(target_sheet),
                op,
            ) {
                out.push_str(&rewritten);
                i += consumed;
                changed |= did_change;
                continue;
            }
        }

        let ch = formula[i..].chars().next().unwrap();
        out.push(ch);
        i += ch.len_utf8();
    }

    (out, changed)
}

fn try_rewrite_ref_token(
    slice: &str,
    applies: bool,
    op: StructuralOp,
) -> Option<(String, usize, bool)> {
    let (r1, len1) = parse_single_ref_at(slice)?;
    // Check for range `Ref1:Ref2`
    if slice.as_bytes().get(len1) == Some(&b':')
        && let Some((r2, len2)) = parse_single_ref_at(&slice[len1 + 1..])
    {
        let total = len1 + 1 + len2;
        if !applies {
            return Some((slice[..total].to_string(), total, false));
        }
        return match shift_range_refs(&r1, &r2, op) {
            Some((n1, n2)) => {
                let s = format!("{}:{}", format_single_ref(&n1), format_single_ref(&n2));
                let diff = s != slice[..total];
                Some((s, total, diff))
            }
            None => Some(("#REF!".to_string(), total, true)),
        };
    }

    if !applies {
        return Some((slice[..len1].to_string(), len1, false));
    }
    match shift_single_ref(&r1, op) {
        Some(n1) => {
            let s = format_single_ref(&n1);
            let diff = s != slice[..len1];
            Some((s, len1, diff))
        }
        None => Some(("#REF!".to_string(), len1, true)),
    }
}

fn rewrite_a1_range_attr(ref_val: &str, op: StructuralOp) -> Option<String> {
    if let Some((a, b)) = ref_val.split_once(':') {
        let (r1, c1) = parse_a1_coords(a).ok()?;
        let (r2, c2) = parse_a1_coords(b).ok()?;
        let p1 = ParsedSingleRef {
            col_abs: false,
            col: c1,
            row_abs: false,
            row: r1,
        };
        let p2 = ParsedSingleRef {
            col_abs: false,
            col: c2,
            row_abs: false,
            row: r2,
        };
        let (n1, n2) = shift_range_refs(&p1, &p2, op)?;
        Some(format!("{}:{}", format_a1(n1.row, n1.col), format_a1(n2.row, n2.col)))
    } else {
        let (r, c) = parse_a1_coords(ref_val).ok()?;
        let p = ParsedSingleRef {
            col_abs: false,
            col: c,
            row_abs: false,
            row: r,
        };
        let n = shift_single_ref(&p, op)?;
        Some(format_a1(n.row, n.col))
    }
}

/// Apply a lossless structural row/column insert or delete to an .xlsx/.xlsm file,
/// shifting coordinates, merges, dimensions, and formulas across ALL sheets,
/// then recalculating all cached values via Formualizer.
pub fn apply_structural_op(
    path: &Path,
    sheet: &str,
    op: StructuralOp,
    output: Option<&Path>,
    in_place: bool,
) -> Result<StructuralReport> {
    let t0 = Instant::now();
    let orig_bytes = std::fs::read(path)
        .with_context(|| format!("failed to read '{}'", path.display()))?;
    let inv = inspect_zip_package(&orig_bytes)?;

    let Some(target_xml_path) = inv.sheet_xml_paths.get(sheet).cloned() else {
        bail!("sheet '{sheet}' not found in workbook");
    };

    let path_to_sheet: BTreeMap<String, String> = inv
        .sheet_xml_paths
        .iter()
        .map(|(k, v)| (v.clone(), k.clone()))
        .collect();

    let mut cells_shifted = 0usize;
    let mut formulas_rewritten = 0usize;

    let mut archive = ZipArchive::new(Cursor::new(&orig_bytes))?;
    let mut patched_zip = Vec::with_capacity(orig_bytes.len() + 8192);
    {
        let mut writer = ZipWriter::new(Cursor::new(&mut patched_zip));
        for i in 0..archive.len() {
            let mut file = archive.by_index(i)?;
            let name = file.name().to_string();

            if name == "xl/calcChain.xml" {
                continue;
            }

            if name.starts_with("xl/charts/") && name.ends_with(".xml") {
                let mut xml = String::new();
                file.read_to_string(&mut xml)?;
                let (new_xml, chart_refs_changed) = rewrite_chart_xml_formulas(&xml, sheet, op);
                formulas_rewritten += chart_refs_changed;
                let opts = SimpleFileOptions::default()
                    .compression_method(zip::CompressionMethod::Deflated);
                writer.start_file(&name, opts)?;
                writer.write_all(new_xml.as_bytes())?;
                continue;
            }

            if let Some(cur_sheet) = path_to_sheet.get(&name) {
                let mut xml = String::new();
                file.read_to_string(&mut xml)?;

                let (mut new_xml, sheet_formulas_changed) =
                    rewrite_all_formulas_in_sheet_xml(&xml, cur_sheet, sheet, op);
                formulas_rewritten += sheet_formulas_changed;

                let mut sheet_modified = sheet_formulas_changed > 0;
                if name == target_xml_path {
                    let (shifted_xml, shifted_count) = shift_target_sheet_xml(&new_xml, op)?;
                    new_xml = shifted_xml;
                    cells_shifted += shifted_count;
                    sheet_modified = true;
                }

                if sheet_modified {
                    let opts = SimpleFileOptions::default()
                        .compression_method(zip::CompressionMethod::Deflated);
                    writer.start_file(&name, opts)?;
                    writer.write_all(new_xml.as_bytes())?;
                } else {
                    // Re-read raw copy via archive? Already read stream; write original bytes unchanged
                    let opts = SimpleFileOptions::default()
                        .compression_method(zip::CompressionMethod::Deflated);
                    writer.start_file(&name, opts)?;
                    writer.write_all(xml.as_bytes())?;
                }
            } else {
                // Byte-identical raw copy for every chart, pivot, macro, theme, drawing, style, media
                writer.raw_copy_file(file)?;
            }
        }
        writer.finish()?;
    }

    // Recalculate all formulas cleanly so every cached value reflects the structural edit
    let recalc = recalculate_xlsx_bytes(&patched_zip, workbook_recalc_options())
        .map_err(|e| anyhow::anyhow!("post-structural recalculation failed: {e}"))?;
    let preservation = compare_zip_parts(&orig_bytes, &recalc.bytes)?;

    let dest: PathBuf = if let Some(out) = output {
        out.to_path_buf()
    } else if in_place {
        path.to_path_buf()
    } else {
        let stem = path.file_stem().and_then(|s| s.to_str()).unwrap_or("output");
        let ext = path.extension().and_then(|s| s.to_str()).unwrap_or("xlsx");
        let parent = path.parent().unwrap_or_else(|| Path::new("."));
        parent.join(format!("{stem}.shifted.{ext}"))
    };

    let parent = dest.parent().unwrap_or_else(|| Path::new("."));
    if !parent.as_os_str().is_empty() {
        std::fs::create_dir_all(parent)?;
    }
    let tmp = parent.join(format!(
        ".{}.{}.tmp",
        dest.file_name().and_then(|s| s.to_str()).unwrap_or("sf"),
        std::process::id()
    ));
    std::fs::write(&tmp, &recalc.bytes)?;
    std::fs::rename(&tmp, &dest)?;

    let (op_name, at, count) = match op {
        StructuralOp::InsertRows { at, count } => ("insert-rows", at, count),
        StructuralOp::DeleteRows { at, count } => ("delete-rows", at, count),
        StructuralOp::InsertCols { at, count } => ("insert-cols", at, count),
        StructuralOp::DeleteCols { at, count } => ("delete-cols", at, count),
    };

    Ok(StructuralReport {
        input_path: path.display().to_string(),
        output_path: dest.display().to_string(),
        sheet: sheet.to_string(),
        operation: op_name.to_string(),
        at,
        count,
        cells_shifted,
        formulas_rewritten,
        formula_cells_recalculated: recalc.formula_cells,
        cache_cells_changed: recalc.cache_cells_changed,
        elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
        preservation,
    })
}

fn rewrite_chart_xml_formulas(
    xml: &str,
    target_sheet: &str,
    op: StructuralOp,
) -> (String, usize) {
    let (step1, c1) = rewrite_chart_tag(xml, "<c:f>", "</c:f>", target_sheet, op);
    let (step2, c2) = rewrite_chart_tag(&step1, "<f>", "</f>", target_sheet, op);
    (step2, c1 + c2)
}

fn rewrite_chart_tag(
    xml: &str,
    open_tag: &str,
    close_tag: &str,
    target_sheet: &str,
    op: StructuralOp,
) -> (String, usize) {
    let mut out = String::with_capacity(xml.len() + 64);
    let mut cursor = 0usize;
    let mut count = 0usize;

    while let Some(rel) = xml[cursor..].find(open_tag) {
        let start = cursor + rel;
        let body_start = start + open_tag.len();
        let Some(close_rel) = xml[body_start..].find(close_tag) else {
            break;
        };
        let body_end = body_start + close_rel;
        let raw_body = &xml[body_start..body_end];
        let (rewritten, changed) = rewrite_formula_refs(raw_body, "", target_sheet, op);
        out.push_str(&xml[cursor..body_start]);
        if changed {
            count += 1;
            out.push_str(&rewritten);
        } else {
            out.push_str(raw_body);
        }
        out.push_str(close_tag);
        cursor = body_end + close_tag.len();
    }
    out.push_str(&xml[cursor..]);
    (out, count)
}

fn rewrite_all_formulas_in_sheet_xml(
    xml: &str,
    current_sheet: &str,
    target_sheet: &str,
    op: StructuralOp,
) -> (String, usize) {
    let mut out = String::with_capacity(xml.len() + 64);
    let mut cursor = 0usize;
    let mut count = 0usize;

    while let Some(rel) = xml[cursor..].find("<f") {
        let start = cursor + rel;
        let next_ch = xml.as_bytes().get(start + 2).copied();
        if !matches!(next_ch, Some(b'>' | b' ' | b'\t' | b'\n' | b'\r')) {
            out.push_str(&xml[cursor..start + 2]);
            cursor = start + 2;
            continue;
        }
        let Some(gt_rel) = xml[start..].find('>') else {
            break;
        };
        let tag_end = start + gt_rel;
        if xml.as_bytes()[tag_end - 1] == b'/' {
            // Self-closing shared formula reference <f t="shared" si="0"/>
            out.push_str(&xml[cursor..=tag_end]);
            cursor = tag_end + 1;
            continue;
        }
        let Some(close_rel) = xml[tag_end + 1..].find("</f>") else {
            break;
        };
        let body_start = tag_end + 1;
        let body_end = body_start + close_rel;
        let raw_body = &xml[body_start..body_end];
        let unescaped = raw_body
            .replace("&amp;", "&")
            .replace("&lt;", "<")
            .replace("&gt;", ">")
            .replace("&quot;", "\"")
            .replace("&apos;", "'");

        let (rewritten, changed) = rewrite_formula_refs(&unescaped, current_sheet, target_sheet, op);
        out.push_str(&xml[cursor..body_start]);
        if changed {
            count += 1;
            let escaped = rewritten
                .replace('&', "&amp;")
                .replace('<', "&lt;")
                .replace('>', "&gt;")
                .replace('"', "&quot;")
                .replace('\'', "&apos;");
            out.push_str(&escaped);
        } else {
            out.push_str(raw_body);
        }
        out.push_str("</f>");
        cursor = body_end + 4;
    }

    out.push_str(&xml[cursor..]);
    (out, count)
}

fn shift_target_sheet_xml(xml: &str, op: StructuralOp) -> Result<(String, usize)> {
    let mut shifted_cells = 0usize;

    // 1. Shift <dimension ref="..."/>, <mergeCell ref="..."/>, <autoFilter ref="..."/>
    let mut working = shift_named_ref_tags(xml, "<dimension ", op);
    working = shift_named_ref_tags(&working, "<mergeCell ", op);
    working = shift_named_ref_tags(&working, "<autoFilter ", op);

    // 2. Shift <row r="..."> and <c r="..."> inside <sheetData>...</sheetData>
    let Some(sd_start) = working.find("<sheetData>") else {
        return Ok((working, 0));
    };
    let body_start = sd_start + "<sheetData>".len();
    let Some(sd_end_rel) = working[body_start..].find("</sheetData>") else {
        return Ok((working, 0));
    };
    let body_end = body_start + sd_end_rel;
    let body = &working[body_start..body_end];

    let mut new_body = String::with_capacity(body.len() + 256);
    let mut pos = 0usize;

    while let Some(rel) = body[pos..].find("<row") {
        let r_start = pos + rel;
        new_body.push_str(&body[pos..r_start]);

        let Some(gt_rel) = body[r_start..].find('>') else {
            new_body.push_str(&body[r_start..]);
            pos = body.len();
            break;
        };
        let open_end = r_start + gt_rel;
        let open_tag = &body[r_start..=open_end];
        let self_closing = open_tag.ends_with("/>");

        let (row_inner, row_end) = if self_closing {
            ("", open_end + 1)
        } else {
            let Some(close_rel) = body[open_end + 1..].find("</row>") else {
                new_body.push_str(&body[r_start..]);
                pos = body.len();
                break;
            };
            let close_start = open_end + 1 + close_rel;
            (&body[open_end + 1..close_start], close_start + 6)
        };

        let row_num = extract_attr(open_tag, "r").and_then(|s| s.parse::<u32>().ok());
        let new_row_num = match (row_num, op) {
            (Some(r), StructuralOp::InsertRows { at, count }) => match shift_index(r, at, count, true) {
                ShiftOutcome::Shifted(nr) => Some(nr),
                ShiftOutcome::Deleted => None,
            },
            (Some(r), StructuralOp::DeleteRows { at, count }) => match shift_index(r, at, count, false) {
                ShiftOutcome::Shifted(nr) => Some(nr),
                ShiftOutcome::Deleted => None,
            },
            (Some(r), _) => Some(r),
            (None, _) => None,
        };

        let Some(final_row) = new_row_num else {
            // Row was deleted
            pos = row_end;
            continue;
        };

        let updated_open = if let Some(orig_r) = row_num {
            if orig_r != final_row {
                open_tag.replacen(&format!("r=\"{orig_r}\""), &format!("r=\"{final_row}\""), 1)
            } else {
                open_tag.to_string()
            }
        } else {
            open_tag.to_string()
        };

        if self_closing {
            new_body.push_str(&updated_open);
        } else {
            let (updated_cells, sc) = shift_cells_in_row(row_inner, op);
            shifted_cells += sc;
            new_body.push_str(&updated_open);
            new_body.push_str(&updated_cells);
            new_body.push_str("</row>");
        }
        pos = row_end;
    }
    new_body.push_str(&body[pos..]);

    let mut final_xml = String::with_capacity(working.len() + 256);
    final_xml.push_str(&working[..body_start]);
    final_xml.push_str(&new_body);
    final_xml.push_str(&working[body_end..]);
    Ok((final_xml, shifted_cells))
}

fn shift_cells_in_row(row_inner: &str, op: StructuralOp) -> (String, usize) {
    let mut out = String::with_capacity(row_inner.len() + 32);
    let mut pos = 0usize;
    let mut shifted = 0usize;

    while let Some(rel) = row_inner[pos..].find("<c") {
        let c_start = pos + rel;
        let next_b = row_inner.as_bytes().get(c_start + 2).copied();
        if !matches!(next_b, Some(b' ' | b'>' | b'\t')) {
            out.push_str(&row_inner[pos..c_start + 2]);
            pos = c_start + 2;
            continue;
        }
        out.push_str(&row_inner[pos..c_start]);

        let Some(gt_rel) = row_inner[c_start..].find('>') else {
            out.push_str(&row_inner[c_start..]);
            pos = row_inner.len();
            break;
        };
        let open_end = c_start + gt_rel;
        let open_tag = &row_inner[c_start..=open_end];
        let self_closing = open_tag.ends_with("/>");

        let c_end = if self_closing {
            open_end + 1
        } else {
            match row_inner[open_end + 1..].find("</c>") {
                Some(cl) => open_end + 1 + cl + 4,
                None => row_inner.len(),
            }
        };

        if let Some(a1) = extract_attr(open_tag, "r")
            && let Ok((r, c)) = parse_a1_coords(&a1)
        {
            let pref = ParsedSingleRef {
                col_abs: false,
                col: c,
                row_abs: false,
                row: r,
            };
            match shift_single_ref(&pref, op) {
                None => {
                    // Cell deleted (e.g. delete-cols)
                    pos = c_end;
                    continue;
                }
                Some(new_ref) => {
                    let new_a1 = format_a1(new_ref.row, new_ref.col);
                    if new_a1 != a1 {
                        shifted += 1;
                        let replaced_open = open_tag.replacen(
                            &format!("r=\"{a1}\""),
                            &format!("r=\"{new_a1}\""),
                            1,
                        );
                        out.push_str(&replaced_open);
                        out.push_str(&row_inner[open_end + 1..c_end]);
                    } else {
                        out.push_str(&row_inner[c_start..c_end]);
                    }
                    pos = c_end;
                    continue;
                }
            }
        }

        out.push_str(&row_inner[c_start..c_end]);
        pos = c_end;
    }

    out.push_str(&row_inner[pos..]);
    (out, shifted)
}

fn shift_named_ref_tags(xml: &str, tag_prefix: &str, op: StructuralOp) -> String {
    let mut out = String::with_capacity(xml.len() + 32);
    let mut pos = 0usize;
    while let Some(rel) = xml[pos..].find(tag_prefix) {
        let start = pos + rel;
        out.push_str(&xml[pos..start]);
        let Some(gt_rel) = xml[start..].find('>') else {
            out.push_str(&xml[start..]);
            pos = xml.len();
            break;
        };
        let end = start + gt_rel;
        let tag = &xml[start..=end];
        if let Some(ref_val) = extract_attr(tag, "ref") {
            match rewrite_a1_range_attr(&ref_val, op) {
                Some(new_ref) if new_ref != ref_val => {
                    out.push_str(&tag.replacen(
                        &format!("ref=\"{ref_val}\""),
                        &format!("ref=\"{new_ref}\""),
                        1,
                    ));
                }
                Some(_) => out.push_str(tag),
                None if tag_prefix == "<mergeCell " => {
                    // Merge cell completely deleted -> drop tag
                }
                None => out.push_str(tag),
            }
        } else {
            out.push_str(tag);
        }
        pos = end + 1;
    }
    out.push_str(&xml[pos..]);
    out
}

fn extract_attr(tag: &str, name: &str) -> Option<String> {
    let needle = format!(" {name}=\"");
    let start = tag.find(&needle)? + needle.len();
    let end = tag[start..].find('"')? + start;
    Some(tag[start..end].to_string())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_formula_row_insert_and_delete() {
        let op_ins = StructuralOp::InsertRows { at: 4, count: 2 };
        let (f, ch) = rewrite_formula_refs("SUM(B2:B7)+B4+LOG10(B2)+\"B4\"", "Model", "Model", op_ins);
        assert!(ch);
        assert_eq!(f, "SUM(B2:B9)+B6+LOG10(B2)+\"B4\"");

        // Cross-sheet reference from Summary pointing to Model
        let (f2, ch2) = rewrite_formula_refs("Model!$B$5+'Other'!B5", "Summary", "Model", op_ins);
        assert!(ch2);
        assert_eq!(f2, "Model!$B$7+'Other'!B5");

        // Deleting row 4 turns direct ref B4 into #REF! and shrinks range B2:B7 -> B2:B6
        let op_del = StructuralOp::DeleteRows { at: 4, count: 1 };
        let (f3, ch3) = rewrite_formula_refs("SUM(B2:B7)+B4+B5", "Model", "Model", op_del);
        assert!(ch3);
        assert_eq!(f3, "SUM(B2:B6)+#REF!+B4");
    }

    #[test]
    fn test_formula_col_insert() {
        let op_ins = StructuralOp::InsertCols { at: 3, count: 1 }; // insert at col C
        let (f, ch) = rewrite_formula_refs("SUM(B2:E2)+C2+B2", "Model", "Model", op_ins);
        assert!(ch);
        assert_eq!(f, "SUM(B2:F2)+D2+B2");
    }
}
