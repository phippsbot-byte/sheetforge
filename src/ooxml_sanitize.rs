use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::io::{Cursor, Read, Write};
use std::time::Instant;

use anyhow::{Context, Result, bail};
use quick_xml::events::Event;
use quick_xml::name::ResolveResult;
use quick_xml::{NsReader, Reader};
use serde::Serialize;
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

use crate::address::{format_a1, parse_a1_coords};
use crate::xml_patch::map_sheet_names_to_paths_budgeted;

const XLDAPR_URI_LOWER: &str = "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}";
const SPREADSHEETML_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const DYNAMIC_ARRAY_NS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";

/// Safety admission ceilings enforced BEFORE decompressing ZIP entries (H13).
pub(crate) const MAX_ARCHIVE_BYTES: usize = 256 << 20; // 256 MiB compressed input
pub(crate) const MAX_ENTRY_EXPANDED_BYTES: u64 = 512 << 20; // 512 MiB single entry
pub(crate) const MAX_TOTAL_EXPANDED_BYTES: u64 = 1024 << 20; // 1 GiB cumulative package

fn parse_a1(token: &str) -> Option<(u32, u32)> {
    parse_a1_coords(token).ok()
}

/// A blocking OOXML or formula defect detected in preflight.
#[derive(Debug, Clone, Serialize)]
pub struct PreflightDefect {
    /// Defect category: "duplicate_row", "out_of_order_row", "unparseable_formula"
    pub kind: String,
    /// Severity: "error" or "warning"
    pub severity: String,
    pub sheet: String,
    /// Representative cell (e.g. "Sheet1!C105") or row (e.g. "row 147").
    pub location: String,
    /// Total occurrences of this defect signature in this sheet.
    pub count: usize,
    /// Affected cell/row locations (capped at 200 entries for JSON ergonomics; `count` has exact total).
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub affected_locations: Vec<String>,
    /// 0-based UTF-8 character offset within the decoded formula (for F4).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub char_offset: Option<usize>,
    /// Quoted offending formula text (for F4).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub formula: Option<String>,
    pub message: String,
    /// Actionable repair hint (e.g. "Append 1 closing parenthesis ')'").
    #[serde(skip_serializing_if = "Option::is_none")]
    pub suggestion: Option<String>,
}

/// A harmless/valid OOXML quirk automatically normalized in memory.
#[derive(Debug, Clone, Serialize)]
pub struct AutoHealNote {
    /// "cm_non_array_or_dangling", "xldapr_uri_case", "stale_dimension", "row_indirect_lowered"
    pub kind: String,
    pub sheet: String,
    pub count: usize,
    pub detail: String,
}

/// Output of preflight inspection and optional in-memory OOXML normalization.
#[derive(Debug, Clone)]
pub struct PreflightResult {
    /// Bytes ready to hand to formualizer (identical to input when nothing needed rewriting).
    pub normalized_bytes: Vec<u8>,
    /// True if any worksheet/metadata entry was normalized in memory.
    #[allow(dead_code)]
    pub was_modified: bool,
    /// Writer reported in `docProps/app.xml` `<Application>` (e.g. "Microsoft Excel", "LibreOffice/24.2").
    pub stored_by: Option<String>,
    /// Harmless OOXML quirks auto-healed in memory (F1, F2, F5).
    pub auto_heals: Vec<AutoHealNote>,
    /// Malformed workbook defects (F3, F4). In strict mode, non-empty defects abort with one combined report.
    pub defects: Vec<PreflightDefect>,
    /// Cells whose formulas were excluded in `--lenient` mode because they could not be parsed.
    pub excluded_unparseable_cells: HashSet<(String, u32, u32)>,
    /// Subset of `excluded_unparseable_cells` that had NO stored `<v>` cache (replaced with `#VALUE!` error).
    pub excluded_without_cache_cells: HashSet<(String, u32, u32)>,
    /// True if ANY remaining active formula in the workbook calls `ROW(` or `COLUMN(` after F5 lowering.
    /// Avoids registering `ArrayRowFn`/`ArrayColumnFn` overrides when unneeded (H4).
    pub needs_array_row_col_ext: bool,
    /// Original raw inner text of `<f>...</f>` for cells where `ROW(INDIRECT(...))` was lowered,
    /// keyed by `(zip_part_path, cell_ref)` so serialization restores ONLY the formula expression
    /// while preserving recalculated structural attributes like dynamic-array `ref="B1:B3"` (Blocker 5).
    pub original_indirect_formulas: HashMap<(String, String), String>,
    /// Original `<c ...>...</c>` markup for cells whose unparseable formulas were excluded under `--lenient`,
    /// keyed by `(zip_part_path, cell_ref)` so serialization restores untouched cells cleanly.
    pub original_excluded_cells: HashMap<(String, String), String>,
    /// Excluded shared-formula families: `(zip_part_path, anchor_a1) -> Vec<follower_a1>`.
    /// If the anchor cell is edited, its followers are NOT restored as orphaned `<f t="shared"/>` (Blocker 8).
    pub excluded_shared_followers_by_anchor: HashMap<(String, String), Vec<String>>,
    pub elapsed_ms: f64,
}

impl PreflightResult {
    pub fn has_blocking_defects(&self) -> bool {
        self.defects.iter().any(|d| d.severity == "error")
    }

    /// Format all blocking defects into ONE comprehensive, human-readable error message (P1-6).
    pub fn format_blocking_error(&self) -> String {
        let mut lines = Vec::new();
        lines.push(format!(
            "Workbook has {} blocking defect group(s) across {} sheet(s) (pass `--lenient` to bypass malformed rows/formulas, or run `sheetforge audit` for full JSON details):",
            self.defects.len(),
            self.defects
                .iter()
                .map(|d| d.sheet.as_str())
                .collect::<BTreeSet<_>>()
                .len()
        ));
        for (i, d) in self.defects.iter().enumerate() {
            let offset_note = d
                .char_offset
                .map(|o| format!(" [char offset {o}]"))
                .unwrap_or_default();
            lines.push(format!(
                "  {}. [{}] {} {} ({} occurrence(s)): {}{}",
                i + 1,
                d.kind,
                d.sheet,
                d.location,
                d.count,
                d.message,
                offset_note
            ));
            if let Some(ref f) = d.formula {
                let preview = if f.chars().count() > 140 {
                    let s: String = f.chars().take(137).collect();
                    format!("{s}...")
                } else {
                    f.clone()
                };
                lines.push(format!("     formula: \"{preview}\""));
            }
            if let Some(ref sug) = d.suggestion {
                lines.push(format!("     fix: {sug}"));
            }
        }
        lines.join("\n")
    }
}

/// Package-wide ZIP admission check enforced BEFORE any XML consumer reads the archive (Blocker 10).
pub(crate) fn validate_xlsx_zip_safety(bytes: &[u8]) -> Result<()> {
    if bytes.len() > MAX_ARCHIVE_BYTES {
        bail!(
            "workbook size {} bytes exceeds maximum supported input size ({MAX_ARCHIVE_BYTES} bytes)",
            bytes.len()
        );
    }
    let mut archive = ZipArchive::new(Cursor::new(bytes))
        .context("failed to open XLSX ZIP archive for safety admission")?;
    let mut declared_total: u64 = 0;
    for i in 0..archive.len() {
        let entry = archive.by_index(i)?;
        let declared = entry.size();
        if declared > MAX_ENTRY_EXPANDED_BYTES {
            bail!(
                "ZIP part '{}' declares uncompressed size {declared} bytes exceeding safety limit ({MAX_ENTRY_EXPANDED_BYTES} bytes)",
                entry.name()
            );
        }
        declared_total = declared_total.saturating_add(declared);
        if declared_total > MAX_TOTAL_EXPANDED_BYTES {
            bail!(
                "ZIP package declares cumulative uncompressed size {declared_total} bytes exceeding safety limit ({MAX_TOTAL_EXPANDED_BYTES} bytes)"
            );
        }
    }
    Ok(())
}

/// Bounded read of a ZIP entry enforcing BOTH per-entry and remaining cumulative budget (Blocker 10).
pub(crate) fn read_zip_entry_bounded_bytes(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    name: &str,
    total_expanded: &mut u64,
) -> Result<Vec<u8>> {
    let entry = archive
        .by_name(name)
        .with_context(|| format!("missing ZIP part '{name}'"))?;
    let remaining = MAX_TOTAL_EXPANDED_BYTES.saturating_sub(*total_expanded);
    let cap = MAX_ENTRY_EXPANDED_BYTES.min(remaining);
    let declared = entry.size();
    if declared > MAX_ENTRY_EXPANDED_BYTES {
        bail!(
            "ZIP part '{name}' declares uncompressed size {declared} bytes exceeding safety limit ({MAX_ENTRY_EXPANDED_BYTES} bytes)"
        );
    }
    if declared > remaining {
        bail!(
            "ZIP part '{name}' declares uncompressed size {declared} bytes exceeding remaining package budget ({remaining} bytes)"
        );
    }
    let mut out = Vec::with_capacity((declared as usize).min(4 << 20));
    let mut limited = entry.take(cap.saturating_add(1));
    limited
        .read_to_end(&mut out)
        .with_context(|| format!("failed reading ZIP part '{name}'"))?;
    if (out.len() as u64) > cap {
        bail!(
            "ZIP part '{name}' exceeded uncompressed safety limit (per-entry={MAX_ENTRY_EXPANDED_BYTES}, remaining={remaining})"
        );
    }
    *total_expanded = total_expanded.saturating_add(out.len() as u64);
    Ok(out)
}

/// Parsed summary of `xl/metadata.xml` used to distinguish valid XLDAPR dynamic arrays from
/// non-dynamic / dangling `cm` attributes (H1 + Blocker 9).
#[derive(Debug, Default)]
struct ParsedMetadata {
    /// 1-based `c/@cm` indices that resolve to a valid, namespace- & URI-verified XLDAPR block.
    valid_xldapr_cms: HashSet<u32>,
    /// True if `xl/metadata.xml` had uppercase XLDAPR GUIDs that we lowercased for formualizer.
    normalized_uri_case: bool,
    /// Normalized metadata XML bytes (if modified).
    normalized_bytes: Option<Vec<u8>>,
}

/// Exact namespace- and direct-parent-stack-validated parser for `xl/metadata.xml` (Item 4 / Blocker 9).
/// Validates the COMPLETE qualified ancestor chain (matching `formualizer-workbook/src/xlsx/metadata/dynamic.rs`):
///   `{SPREADSHEETML_NS}metadata`
///     `-> {SPREADSHEETML_NS}futureMetadata[@name="XLDAPR"]`
///     `-> {SPREADSHEETML_NS}bk` (exactly 1 `{SPREADSHEETML_NS}extLst` child)
///     `-> {SPREADSHEETML_NS}extLst` (exactly 1 `{SPREADSHEETML_NS}ext` child)
///     `-> {SPREADSHEETML_NS}ext[@uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"]`
///     `-> {DYNAMIC_ARRAY_NS}dynamicArrayProperties[@fDynamic="1"|"true"]`
fn inspect_metadata_xml(raw: &[u8]) -> ParsedMetadata {
    let mut out = ParsedMetadata::default();
    let Ok(xml_str) = std::str::from_utf8(raw) else {
        return out;
    };

    // Case-insensitively normalize `{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}` -> lowercase
    let mut working = xml_str.to_string();
    let lower = working.to_ascii_lowercase();
    let mut replacements: Vec<(usize, usize)> = Vec::new();
    let mut scan = 0;
    while let Some(pos) = lower[scan..].find(XLDAPR_URI_LOWER) {
        let abs = scan + pos;
        let orig = &working[abs..abs + XLDAPR_URI_LOWER.len()];
        if orig != XLDAPR_URI_LOWER {
            replacements.push((abs, abs + XLDAPR_URI_LOWER.len()));
        }
        scan = abs + XLDAPR_URI_LOWER.len();
    }
    if !replacements.is_empty() {
        let mut rebuilt = String::with_capacity(working.len());
        let mut last = 0;
        for (s, e) in replacements {
            rebuilt.push_str(&working[last..s]);
            rebuilt.push_str(XLDAPR_URI_LOWER);
            last = e;
        }
        rebuilt.push_str(&working[last..]);
        working = rebuilt;
        out.normalized_uri_case = true;
        out.normalized_bytes = Some(working.as_bytes().to_vec());
    }

    let mut reader = NsReader::from_str(&working);
    reader.config_mut().trim_text(false);

    let ss_ns = SPREADSHEETML_NS.as_bytes();
    let da_ns = DYNAMIC_ARRAY_NS.as_bytes();

    // Full qualified element stack: (ns_uri, local_name, is_xldapr_context)
    let mut stack: Vec<(Vec<u8>, Vec<u8>, bool)> = Vec::new();
    let stack_matches = |st: &[(Vec<u8>, Vec<u8>, bool)], expected: &[(&[u8], &[u8])]| -> bool {
        st.len() == expected.len()
            && st
                .iter()
                .zip(expected.iter())
                .all(|((ns, loc, _), (ens, eloc))| ns.as_slice() == *ens && loc.as_slice() == *eloc)
    };

    let mut xldapr_type_idx: Option<u32> = None;
    let mut type_count: u32 = 0;
    let mut cur_bk_ext_lst_count: u32 = 0;
    let mut cur_bk_ext_count: u32 = 0;
    let mut cur_bk_valid_ext_uri = false;
    let mut cur_bk_has_dyn = false;
    let mut cur_bk_invalid = false;
    let mut future_bk_valid: Vec<bool> = Vec::new();

    let mut cell_bk_idx: u32 = 0;
    let mut cur_cell_bk_valid = false;

    loop {
        match reader.read_resolved_event() {
            Ok((ns, Event::Start(ref e))) => {
                let ns_bytes: &[u8] = match &ns {
                    ResolveResult::Bound(b) => b.as_ref(),
                    ResolveResult::Unbound | ResolveResult::Unknown(_) => b"",
                };
                let local = e.local_name().as_ref().to_vec();
                let mut ctx_flag = false;

                if stack_matches(&stack, &[(ss_ns, b"metadata"), (ss_ns, b"metadataTypes")])
                    && ns_bytes == ss_ns
                    && local.as_slice() == b"metadataType"
                {
                    type_count += 1;
                    if attr_value_str(e, b"name").as_deref() == Some("XLDAPR") {
                        xldapr_type_idx = Some(type_count);
                    }
                } else if stack_matches(&stack, &[(ss_ns, b"metadata")])
                    && ns_bytes == ss_ns
                    && local.as_slice() == b"futureMetadata"
                {
                    ctx_flag = attr_value_str(e, b"name").as_deref() == Some("XLDAPR");
                } else if stack_matches(&stack, &[(ss_ns, b"metadata"), (ss_ns, b"futureMetadata")])
                    && stack[1].2
                    && ns_bytes == ss_ns
                    && local.as_slice() == b"bk"
                {
                    ctx_flag = true;
                    cur_bk_ext_lst_count = 0;
                    cur_bk_ext_count = 0;
                    cur_bk_valid_ext_uri = false;
                    cur_bk_has_dyn = false;
                    cur_bk_invalid = false;
                } else if stack_matches(
                    &stack,
                    &[
                        (ss_ns, b"metadata"),
                        (ss_ns, b"futureMetadata"),
                        (ss_ns, b"bk"),
                    ],
                ) && stack[2].2
                {
                    if ns_bytes == ss_ns && local.as_slice() == b"extLst" {
                        cur_bk_ext_lst_count += 1;
                        ctx_flag = true;
                    } else {
                        cur_bk_invalid = true;
                    }
                } else if stack_matches(
                    &stack,
                    &[
                        (ss_ns, b"metadata"),
                        (ss_ns, b"futureMetadata"),
                        (ss_ns, b"bk"),
                        (ss_ns, b"extLst"),
                    ],
                ) && stack[3].2
                {
                    if ns_bytes == ss_ns
                        && local.as_slice() == b"ext"
                        && attr_value_str(e, b"uri").as_deref() == Some(XLDAPR_URI_LOWER)
                    {
                        cur_bk_ext_count += 1;
                        cur_bk_valid_ext_uri = true;
                        ctx_flag = true;
                    } else {
                        cur_bk_invalid = true;
                    }
                } else if stack_matches(
                    &stack,
                    &[
                        (ss_ns, b"metadata"),
                        (ss_ns, b"futureMetadata"),
                        (ss_ns, b"bk"),
                        (ss_ns, b"extLst"),
                        (ss_ns, b"ext"),
                    ],
                ) && stack[4].2
                {
                    if ns_bytes == da_ns && local.as_slice() == b"dynamicArrayProperties" {
                        if matches!(
                            attr_value_str(e, b"fDynamic").as_deref(),
                            Some("1" | "true")
                        ) {
                            cur_bk_has_dyn = true;
                        }
                    } else {
                        cur_bk_invalid = true;
                    }
                } else if stack.len() >= 3 && stack[2].2 && stack[1].1.as_slice() == b"futureMetadata" {
                    // Any extra nested wrapper inside futureMetadata/bk invalidates strict binding
                    cur_bk_invalid = true;
                } else if stack_matches(&stack, &[(ss_ns, b"metadata"), (ss_ns, b"cellMetadata")])
                    && ns_bytes == ss_ns
                    && local.as_slice() == b"bk"
                {
                    cell_bk_idx += 1;
                    cur_cell_bk_valid = false;
                    ctx_flag = true;
                } else if stack_matches(
                    &stack,
                    &[
                        (ss_ns, b"metadata"),
                        (ss_ns, b"cellMetadata"),
                        (ss_ns, b"bk"),
                    ],
                ) && stack[2].2
                    && ns_bytes == ss_ns
                    && local.as_slice() == b"rc"
                {
                    let t_val = attr_value_str(e, b"t").and_then(|s| s.parse::<u32>().ok());
                    let v_val = attr_value_str(e, b"v").and_then(|s| s.parse::<u32>().ok());
                    if let (Some(xt), Some(t), Some(v)) = (xldapr_type_idx, t_val, v_val) {
                        if t == xt && future_bk_valid.get(v as usize).copied().unwrap_or(false) {
                            cur_cell_bk_valid = true;
                        }
                    }
                }

                stack.push((ns_bytes.to_vec(), local, ctx_flag));
            }
            Ok((ns, Event::Empty(ref e))) => {
                let ns_bytes: &[u8] = match &ns {
                    ResolveResult::Bound(b) => b.as_ref(),
                    ResolveResult::Unbound | ResolveResult::Unknown(_) => b"",
                };
                let local_name = e.local_name();
                let local = local_name.as_ref();

                if stack_matches(&stack, &[(ss_ns, b"metadata"), (ss_ns, b"metadataTypes")])
                    && ns_bytes == ss_ns
                    && local == b"metadataType"
                {
                    type_count += 1;
                    if attr_value_str(e, b"name").as_deref() == Some("XLDAPR") {
                        xldapr_type_idx = Some(type_count);
                    }
                } else if stack_matches(&stack, &[(ss_ns, b"metadata"), (ss_ns, b"futureMetadata")])
                    && stack[1].2
                    && ns_bytes == ss_ns
                    && local == b"bk"
                {
                    future_bk_valid.push(false);
                } else if stack_matches(
                    &stack,
                    &[
                        (ss_ns, b"metadata"),
                        (ss_ns, b"futureMetadata"),
                        (ss_ns, b"bk"),
                        (ss_ns, b"extLst"),
                        (ss_ns, b"ext"),
                    ],
                ) && stack[4].2
                {
                    if ns_bytes == da_ns && local == b"dynamicArrayProperties" {
                        if matches!(
                            attr_value_str(e, b"fDynamic").as_deref(),
                            Some("1" | "true")
                        ) {
                            cur_bk_has_dyn = true;
                        }
                    } else {
                        cur_bk_invalid = true;
                    }
                } else if stack.len() >= 3 && stack[2].2 && stack[1].1.as_slice() == b"futureMetadata" {
                    cur_bk_invalid = true;
                } else if stack_matches(&stack, &[(ss_ns, b"metadata"), (ss_ns, b"cellMetadata")])
                    && ns_bytes == ss_ns
                    && local == b"bk"
                {
                    cell_bk_idx += 1;
                } else if stack_matches(
                    &stack,
                    &[
                        (ss_ns, b"metadata"),
                        (ss_ns, b"cellMetadata"),
                        (ss_ns, b"bk"),
                    ],
                ) && stack[2].2
                    && ns_bytes == ss_ns
                    && local == b"rc"
                {
                    let t_val = attr_value_str(e, b"t").and_then(|s| s.parse::<u32>().ok());
                    let v_val = attr_value_str(e, b"v").and_then(|s| s.parse::<u32>().ok());
                    if let (Some(xt), Some(t), Some(v)) = (xldapr_type_idx, t_val, v_val) {
                        if t == xt && future_bk_valid.get(v as usize).copied().unwrap_or(false) {
                            cur_cell_bk_valid = true;
                        }
                    }
                }
            }
            Ok((_, Event::End(_))) => {
                if let Some((ns_pop, loc_pop, flag_pop)) = stack.pop() {
                    if flag_pop
                        && ns_pop.as_slice() == ss_ns
                        && loc_pop.as_slice() == b"bk"
                        && stack_matches(
                            &stack,
                            &[(ss_ns, b"metadata"), (ss_ns, b"futureMetadata")],
                        )
                    {
                        let valid = !cur_bk_invalid
                            && cur_bk_ext_lst_count == 1
                            && cur_bk_ext_count == 1
                            && cur_bk_valid_ext_uri
                            && cur_bk_has_dyn;
                        future_bk_valid.push(valid);
                    } else if flag_pop
                        && ns_pop.as_slice() == ss_ns
                        && loc_pop.as_slice() == b"bk"
                        && stack_matches(&stack, &[(ss_ns, b"metadata"), (ss_ns, b"cellMetadata")])
                    {
                        if cur_cell_bk_valid {
                            out.valid_xldapr_cms.insert(cell_bk_idx);
                        }
                    }
                }
            }
            Ok((_, Event::Eof)) => break,
            Err(_) => {
                out.valid_xldapr_cms.clear();
                break;
            }
            _ => {}
        }
    }
    out
}

/// Preflight and normalize an `.xlsx`/`.xlsm` package in memory before handing it to formualizer.
pub fn preflight_and_normalize_xlsx(bytes: &[u8], lenient: bool) -> Result<PreflightResult> {
    let t0 = Instant::now();
    // Blocker 10: enforce package-wide ZIP safety admission BEFORE any XML consumer reads the archive!
    validate_xlsx_zip_safety(bytes)?;

    let mut archive = ZipArchive::new(Cursor::new(bytes))
        .context("failed to open XLSX ZIP archive for preflight")?;
    let mut total_expanded: u64 = 0;
    let sheet_paths = map_sheet_names_to_paths_budgeted(&mut archive, &mut total_expanded)?;

    // Detect writer from docProps/app.xml (namespace-aware quick-xml, L3)
    let stored_by = if archive.by_name("docProps/app.xml").is_ok() {
        let b = read_zip_entry_bounded_bytes(&mut archive, "docProps/app.xml", &mut total_expanded)?;
        extract_app_writer(&b)
    } else {
        None
    };

    // Inspect xl/metadata.xml (H1 + Blocker 9: resolve namespace- & URI-verified XLDAPR bindings)
    let has_metadata_part = archive.by_name("xl/metadata.xml").is_ok();
    let parsed_meta = if has_metadata_part {
        let meta_bytes =
            read_zip_entry_bounded_bytes(&mut archive, "xl/metadata.xml", &mut total_expanded)?;
        inspect_metadata_xml(&meta_bytes)
    } else {
        ParsedMetadata::default()
    };

    let mut auto_heals: Vec<AutoHealNote> = Vec::new();
    let mut defects: Vec<PreflightDefect> = Vec::new();
    let mut excluded_unparseable_cells: HashSet<(String, u32, u32)> = HashSet::new();
    let mut excluded_without_cache_cells: HashSet<(String, u32, u32)> = HashSet::new();
    let mut original_indirect_formulas: HashMap<(String, String), String> = HashMap::new();
    let mut original_excluded_cells: HashMap<(String, String), String> = HashMap::new();
    let mut excluded_shared_followers_by_anchor: HashMap<(String, String), Vec<String>> =
        HashMap::new();
    let mut modified_parts: HashMap<String, Vec<u8>> = HashMap::new();
    let mut any_remaining_cm = false;
    let mut needs_array_row_col_ext = false;

    if parsed_meta.normalized_uri_case && !parsed_meta.valid_xldapr_cms.is_empty() {
        if let Some(ref nb) = parsed_meta.normalized_bytes {
            modified_parts.insert("xl/metadata.xml".to_string(), nb.clone());
        }
        auto_heals.push(AutoHealNote {
            kind: "xldapr_uri_case".into(),
            sheet: "xl/metadata.xml".into(),
            count: 1,
            detail: "Normalized uppercase XLDAPR metadata URI to lowercase for strict OOXML dynamic-array binding.".into(),
        });
    }

    // Detect legacy-formula evidence matching Formualizer's `LegacyFormulaEvidence::CalcChain`:
    // when a workbook has `xl/calcChain.xml` or valid `XLDAPR` metadata, ordinary non-array cells
    // undergo Excel implicit intersection (`@ROW(...)`), so F5 lowering must NOT rewrite them
    // outside explicit array contexts (e.g., `t="array"` or inside `SUMPRODUCT(...)`).
    let has_calc_chain = archive.file_names().any(|n| {
        let lower = n.to_ascii_lowercase();
        lower == "xl/calcchain.xml" || lower.ends_with("/calcchain.xml")
    });
    let has_legacy_evidence = has_calc_chain || !parsed_meta.valid_xldapr_cms.is_empty();

    for (sheet_name, part_path) in &sheet_paths {
        let raw_xml_bytes =
            read_zip_entry_bounded_bytes(&mut archive, part_path, &mut total_expanded)?;
        let xml_str = std::str::from_utf8(&raw_xml_bytes)
            .with_context(|| format!("worksheet '{part_path}' is not valid UTF-8"))?;

        let sheet_out = sanitize_worksheet_xml(
            sheet_name,
            xml_str,
            lenient,
            &parsed_meta.valid_xldapr_cms,
            has_legacy_evidence,
        )?;

        if sheet_out.any_cm_remaining {
            any_remaining_cm = true;
        }
        if sheet_out.needs_array_row_col_ext {
            needs_array_row_col_ext = true;
        }
        auto_heals.extend(sheet_out.auto_heals);
        defects.extend(sheet_out.defects);
        for (r, c) in sheet_out.excluded_unparseable {
            excluded_unparseable_cells.insert((sheet_name.clone(), r, c));
        }
        for (r, c) in sheet_out.excluded_without_cache {
            excluded_without_cache_cells.insert((sheet_name.clone(), r, c));
        }
        for (a1, orig_f) in sheet_out.original_indirect_formulas {
            original_indirect_formulas.insert((part_path.clone(), a1), orig_f);
        }
        for (a1, orig_c) in sheet_out.original_excluded_cells {
            original_excluded_cells.insert((part_path.clone(), a1), orig_c);
        }
        for (anchor_a1, followers) in sheet_out.excluded_shared_followers_by_anchor {
            excluded_shared_followers_by_anchor.insert((part_path.clone(), anchor_a1), followers);
        }
        if let Some(new_xml) = sheet_out.rewritten_xml {
            modified_parts.insert(part_path.clone(), new_xml.into_bytes());
        }
    }

    // Drop xl/metadata.xml ONLY if we stripped cm on some cells AND no cells still reference cm
    // AND metadata was not valid XLDAPR (so we never drop valid dynamic-array metadata).
    let stripped_any_cm = auto_heals
        .iter()
        .any(|h| h.kind == "cm_non_array_or_dangling");
    let drop_metadata = has_metadata_part
        && stripped_any_cm
        && !any_remaining_cm
        && parsed_meta.valid_xldapr_cms.is_empty();

    let was_modified = !modified_parts.is_empty() || drop_metadata;
    let normalized_bytes = if !was_modified {
        bytes.to_vec()
    } else {
        rebuild_zip_with_overrides(bytes, &modified_parts, drop_metadata, &mut total_expanded)?
    };

    Ok(PreflightResult {
        normalized_bytes,
        was_modified,
        stored_by,
        auto_heals,
        defects,
        excluded_unparseable_cells,
        excluded_without_cache_cells,
        needs_array_row_col_ext,
        original_indirect_formulas,
        original_excluded_cells,
        excluded_shared_followers_by_anchor,
        elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
    })
}

/// After formualizer recalculates & writes back the XLSX, surgically restore:
/// 1. Original `<f ...>...</f>` markup on `ROW(INDIRECT(...))` cells (keeping the freshly calculated `<v>`),
/// 2. Original `<c ...>...</c>` markup on untouched unparseable cells excluded under `--lenient`.
///
/// Any coordinate in `edited_coords` (`(sheet_name, row, col)`) is NEVER restored (fixes C1!).
pub fn restore_original_formulas_lossless(
    xlsx_bytes: &[u8],
    preflight: &PreflightResult,
    edited_coords: &HashSet<(String, u32, u32)>,
) -> Result<Vec<u8>> {
    if preflight.original_indirect_formulas.is_empty()
        && preflight.original_excluded_cells.is_empty()
    {
        return Ok(xlsx_bytes.to_vec());
    }
    validate_xlsx_zip_safety(xlsx_bytes)?;

    let mut archive = ZipArchive::new(Cursor::new(xlsx_bytes))
        .context("failed to open recalculated XLSX for formula restoration")?;
    let mut total_expanded = 0u64;
    let sheet_paths = map_sheet_names_to_paths_budgeted(&mut archive, &mut total_expanded)?;
    let path_to_sheet: HashMap<String, String> = sheet_paths
        .into_iter()
        .map(|(name, path)| (path, name))
        .collect();

    // Case-insensitive edited coordinate lookup so `gs!A1` matches `GS!A1` too!
    let edited_ci: HashSet<(String, u32, u32)> = edited_coords
        .iter()
        .map(|(s, r, c)| (s.to_ascii_lowercase(), *r, *c))
        .collect();

    // Blocker 8: if an excluded shared-formula anchor was edited, suppress restoration of ALL
    // followers in that shared family so no orphaned `<f t="shared" si="N"/>` is resurrected!
    let mut suppressed_followers: HashSet<(String, String)> = HashSet::new();
    for ((part, anchor_a1), followers) in &preflight.excluded_shared_followers_by_anchor {
        if let (Some(sheet), Some((r, c))) = (path_to_sheet.get(part), parse_a1(anchor_a1)) {
            if edited_ci.contains(&(sheet.to_ascii_lowercase(), r, c)) {
                for flw in followers {
                    suppressed_followers.insert((part.clone(), flw.clone()));
                }
            }
        }
    }

    let mut per_part_indirect: HashMap<String, HashMap<String, String>> = HashMap::new();
    for ((part, a1), orig_f_inner) in &preflight.original_indirect_formulas {
        if let (Some(sheet), Some((r, c))) = (path_to_sheet.get(part), parse_a1(a1)) {
            if edited_ci.contains(&(sheet.to_ascii_lowercase(), r, c)) {
                continue;
            }
        }
        per_part_indirect
            .entry(part.clone())
            .or_default()
            .insert(a1.clone(), orig_f_inner.clone());
    }

    let mut per_part_excluded: HashMap<String, HashMap<String, String>> = HashMap::new();
    for ((part, a1), orig_c) in &preflight.original_excluded_cells {
        if suppressed_followers.contains(&(part.clone(), a1.clone())) {
            continue;
        }
        if let (Some(sheet), Some((r, c))) = (path_to_sheet.get(part), parse_a1(a1)) {
            if edited_ci.contains(&(sheet.to_ascii_lowercase(), r, c)) {
                continue;
            }
        }
        per_part_excluded
            .entry(part.clone())
            .or_default()
            .insert(a1.clone(), orig_c.clone());
    }

    let mut affected_parts: BTreeSet<String> = BTreeSet::new();
    affected_parts.extend(per_part_indirect.keys().cloned());
    affected_parts.extend(per_part_excluded.keys().cloned());
    if affected_parts.is_empty() {
        return Ok(xlsx_bytes.to_vec());
    }

    let mut overrides: HashMap<String, Vec<u8>> = HashMap::new();

    for part in affected_parts {
        let raw = read_zip_entry_bounded_bytes(&mut archive, &part, &mut total_expanded)?;
        let xml_str = std::str::from_utf8(&raw)
            .with_context(|| format!("worksheet '{part}' is not valid UTF-8"))?;
        let indirect_map = per_part_indirect.get(&part);
        let excluded_map = per_part_excluded.get(&part);
        if let Some(restored) = restore_cells_in_sheet_xml(xml_str, indirect_map, excluded_map) {
            overrides.insert(part, restored.into_bytes());
        }
    }

    if overrides.is_empty() {
        return Ok(xlsx_bytes.to_vec());
    }
    rebuild_zip_with_overrides(xlsx_bytes, &overrides, false, &mut total_expanded)
}

fn event_tag_start(xml: &str, pos_before: usize) -> usize {
    if xml.as_bytes().get(pos_before) == Some(&b'<') {
        pos_before
    } else {
        xml[..pos_before.min(xml.len())]
            .rfind('<')
            .unwrap_or(pos_before)
    }
}

/// Span-exact quick-xml restoration:
/// - For lowered F5 cells (`indirect_map`): replaces ONLY the inner text of `<f ...>...</f>`,
///   preserving recalculated structural attributes like dynamic-array `ref="B1:B3"` AND prefixes (Blocker 5/7)!
/// - For untouched lenient excluded cells (`excluded_map`): restores original `<c ...>...</c>`.
/// - Tracks implicit row/column coordinates so cells without `r="..."` are restored accurately (Blocker 7)!
fn restore_cells_in_sheet_xml(
    xml: &str,
    indirect_map: Option<&HashMap<String, String>>,
    excluded_map: Option<&HashMap<String, String>>,
) -> Option<String> {
    let mut reader = Reader::from_str(xml);
    reader.config_mut().trim_text(false);

    let mut patches: Vec<(usize, usize, String)> = Vec::new();
    let mut cur_row_num: u32 = 0;
    let mut cur_col_num: u32 = 0;
    let mut cur_cell_start: Option<usize> = None;
    let mut cur_cell_a1: Option<String> = None;
    let mut cur_f_inner_start: Option<usize> = None;

    loop {
        let pos_before = reader.buffer_position() as usize;
        match reader.read_event() {
            Ok(Event::Start(ref e)) => {
                let pos_after = reader.buffer_position() as usize;
                let local = e.local_name();
                match local.as_ref() {
                    b"row" => {
                        let r_num = attr_value_str(e, b"r")
                            .and_then(|s| s.parse::<u32>().ok())
                            .unwrap_or_else(|| cur_row_num.saturating_add(1));
                        cur_row_num = r_num;
                        cur_col_num = 0;
                    }
                    b"c" => {
                        let start = event_tag_start(xml, pos_before);
                        let a1 = match attr_value_str(e, b"r") {
                            Some(tok) => {
                                if let Some((_, pc)) = parse_a1(&tok) {
                                    cur_col_num = pc;
                                }
                                tok
                            }
                            None => {
                                cur_col_num = cur_col_num.saturating_add(1);
                                format_a1(cur_row_num.max(1), cur_col_num)
                            }
                        };
                        cur_cell_start = Some(start);
                        cur_cell_a1 = Some(a1);
                        cur_f_inner_start = None;
                    }
                    b"f" if cur_cell_a1.is_some() => {
                        cur_f_inner_start = Some(pos_after);
                    }
                    _ => {}
                }
            }
            Ok(Event::Empty(ref e)) => {
                let pos_after = reader.buffer_position() as usize;
                let local = e.local_name();
                if local.as_ref() == b"row" {
                    let r_num = attr_value_str(e, b"r")
                        .and_then(|s| s.parse::<u32>().ok())
                        .unwrap_or_else(|| cur_row_num.saturating_add(1));
                    cur_row_num = r_num;
                    cur_col_num = 0;
                } else if local.as_ref() == b"c" {
                    let a1 = match attr_value_str(e, b"r") {
                        Some(tok) => {
                            if let Some((_, pc)) = parse_a1(&tok) {
                                cur_col_num = pc;
                            }
                            tok
                        }
                        None => {
                            cur_col_num = cur_col_num.saturating_add(1);
                            format_a1(cur_row_num.max(1), cur_col_num)
                        }
                    };
                    if let Some(orig_c) = excluded_map.and_then(|m| m.get(&a1)) {
                        let start = event_tag_start(xml, pos_before);
                        patches.push((start, pos_after, orig_c.clone()));
                    }
                }
            }
            Ok(Event::End(ref e)) => {
                let pos_after = reader.buffer_position() as usize;
                let end_start = event_tag_start(xml, pos_before);
                let local = e.local_name();
                if local.as_ref() == b"f" {
                    if let (Some(inner_start), Some(a1)) = (cur_f_inner_start.take(), &cur_cell_a1)
                    {
                        if let Some(orig_f_inner) = indirect_map.and_then(|m| m.get(a1)) {
                            patches.push((inner_start, end_start, orig_f_inner.clone()));
                        }
                    }
                } else if local.as_ref() == b"c" {
                    if let (Some(cs), Some(a1)) = (cur_cell_start.take(), cur_cell_a1.take()) {
                        if let Some(orig_c) = excluded_map.and_then(|m| m.get(&a1)) {
                            patches.push((cs, pos_after, orig_c.clone()));
                        }
                    }
                    cur_f_inner_start = None;
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    if patches.is_empty() {
        return None;
    }
    Some(apply_byte_patches(xml, patches))
}

fn apply_byte_patches(xml: &str, mut patches: Vec<(usize, usize, String)>) -> String {
    patches.sort_by_key(|(s, _, _)| *s);
    let mut out = String::with_capacity(xml.len() + 256);
    let mut cursor = 0usize;
    for (s, e, rep) in patches {
        if s < cursor || s > e || e > xml.len() {
            continue;
        }
        out.push_str(&xml[cursor..s]);
        out.push_str(&rep);
        cursor = e;
    }
    out.push_str(&xml[cursor..]);
    out
}

fn rebuild_zip_with_overrides(
    orig_bytes: &[u8],
    overrides: &HashMap<String, Vec<u8>>,
    drop_metadata: bool,
    total_expanded: &mut u64,
) -> Result<Vec<u8>> {
    let mut archive = ZipArchive::new(Cursor::new(orig_bytes))?;
    let mut out_buf = Cursor::new(Vec::with_capacity(orig_bytes.len()));
    {
        let mut writer = ZipWriter::new(&mut out_buf);
        for i in 0..archive.len() {
            let file = archive.by_index(i)?;
            let name = file.name().to_string();
            if drop_metadata && name == "xl/metadata.xml" {
                continue;
            }
            let opts = SimpleFileOptions::default().compression_method(file.compression());
            if let Some(new_data) = overrides.get(&name) {
                writer.start_file(&name, opts)?;
                writer.write_all(new_data)?;
            } else if drop_metadata
                && (name == "[Content_Types].xml" || name == "xl/_rels/workbook.xml.rels")
            {
                let remaining = MAX_TOTAL_EXPANDED_BYTES.saturating_sub(*total_expanded);
                let cap = MAX_ENTRY_EXPANDED_BYTES.min(remaining);
                let mut raw = Vec::new();
                file.take(cap.saturating_add(1))
                    .read_to_end(&mut raw)
                    .with_context(|| format!("failed reading ZIP entry '{name}'"))?;
                let actual = raw.len() as u64;
                if actual > MAX_ENTRY_EXPANDED_BYTES {
                    bail!(
                        "XLSX entry '{name}' actual expanded size exceeds limit ({MAX_ENTRY_EXPANDED_BYTES} bytes)"
                    );
                }
                *total_expanded = total_expanded.saturating_add(actual);
                if *total_expanded > MAX_TOTAL_EXPANDED_BYTES {
                    bail!(
                        "XLSX cumulative actual expanded size exceeds limit ({MAX_TOTAL_EXPANDED_BYTES} bytes)"
                    );
                }
                let cleaned = strip_metadata_refs_from_xml(&raw, &name);
                writer.start_file(&name, opts)?;
                writer.write_all(&cleaned)?;
            } else {
                writer.raw_copy_file(file)?;
            }
        }
        writer.finish()?;
    }
    Ok(out_buf.into_inner())
}

fn strip_metadata_refs_from_xml(raw: &[u8], part_name: &str) -> Vec<u8> {
    let Ok(s) = std::str::from_utf8(raw) else {
        return raw.to_vec();
    };
    let needle = if part_name == "[Content_Types].xml" {
        "metadata.xml"
    } else {
        "sheetMetadata"
    };
    if !s.contains(needle) {
        return raw.to_vec();
    }
    let mut reader = Reader::from_str(s);
    reader.config_mut().trim_text(false);
    let mut patches: Vec<(usize, usize, String)> = Vec::new();
    loop {
        let pos_before = reader.buffer_position() as usize;
        match reader.read_event() {
            Ok(Event::Empty(_)) => {
                let pos_after = reader.buffer_position() as usize;
                let start = event_tag_start(s, pos_before);
                let slice = &s[start..pos_after];
                if slice.contains(needle) {
                    patches.push((start, pos_after, String::new()));
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    if patches.is_empty() {
        raw.to_vec()
    } else {
        apply_byte_patches(s, patches).into_bytes()
    }
}

/// Namespace-aware extraction of `<Application>` (and optional `<AppVersion>`) from `docProps/app.xml` (L3).
fn extract_app_writer(app_xml: &[u8]) -> Option<String> {
    let s = std::str::from_utf8(app_xml).ok()?;
    let mut reader = Reader::from_str(s);
    reader.config_mut().trim_text(false);
    let mut cur_tag: Option<&'static str> = None;
    let mut buf = String::new();
    let mut app: Option<String> = None;
    let mut ver: Option<String> = None;
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"Application" => {
                    cur_tag = Some("app");
                    buf.clear();
                }
                b"AppVersion" => {
                    cur_tag = Some("ver");
                    buf.clear();
                }
                _ => {}
            },
            Ok(Event::Text(ref t)) if cur_tag.is_some() => {
                if let Ok(decoded) = t.unescape() {
                    buf.push_str(&decoded);
                }
            }
            Ok(Event::End(ref e)) => match e.local_name().as_ref() {
                b"Application" if cur_tag == Some("app") => {
                    let trimmed = buf.trim().to_string();
                    if !trimmed.is_empty() {
                        app = Some(trimmed);
                    }
                    cur_tag = None;
                }
                b"AppVersion" if cur_tag == Some("ver") => {
                    let trimmed = buf.trim().to_string();
                    if !trimmed.is_empty() {
                        ver = Some(trimmed);
                    }
                    cur_tag = None;
                }
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    match (app, ver) {
        (Some(a), Some(v)) if !a.contains(&v) => Some(format!("{a} ({v})")),
        (Some(a), _) => Some(a),
        _ => None,
    }
}

fn attr_value_str(
    e: &quick_xml::events::BytesStart<'_>,
    target_unqualified: &[u8],
) -> Option<String> {
    for attr in e.attributes().flatten() {
        // Exact raw key comparison: ONLY unqualified OOXML attributes match (never `b:uri` / `b:name` / `b:fDynamic`!)
        if attr.key.as_ref() == target_unqualified {
            return attr.unescape_value().ok().map(|s| s.into_owned());
        }
    }
    None
}

struct SheetSanitizeOut {
    rewritten_xml: Option<String>,
    auto_heals: Vec<AutoHealNote>,
    defects: Vec<PreflightDefect>,
    excluded_unparseable: Vec<(u32, u32)>,
    excluded_without_cache: Vec<(u32, u32)>,
    original_indirect_formulas: HashMap<String, String>,
    original_excluded_cells: HashMap<String, String>,
    excluded_shared_followers_by_anchor: HashMap<String, Vec<String>>,
    any_cm_remaining: bool,
    needs_array_row_col_ext: bool,
}

#[derive(Debug, Clone)]
struct ParsedCellSpan {
    start: usize,
    end: usize,
    open_end: usize,
    row: u32,
    col: u32,
    a1: String,
    prefix: String,
    cell_type: Option<String>,
    has_cm_attr: bool,
    cm: Option<u32>,
    f_span: Option<(usize, usize)>,
    f_open_end: Option<usize>,
    f_text_span: Option<(usize, usize)>,
    f_is_empty: bool,
    f_type: Option<String>,
    f_ref: Option<String>,
    f_shared_si: Option<u32>,
    v_has_nonempty: bool,
    v_is_non_integer: bool,
}

#[derive(Debug, Clone)]
struct ParsedRowSpan {
    start: usize,
    end: usize,
    row_num: u32,
    cells: Vec<ParsedCellSpan>,
}

/// Full `quick-xml` byte-span scan of a single worksheet:
/// - Handles multiline tags, single quotes, namespace prefixes (`<x:row>`), paired `<dimension>...</dimension>`,
///   empty `<row/>`, implicit cell coordinates (H5).
/// - Validates formulas with `formualizer_parse::parser::parse` + handles shared formula families (H6).
/// - Single-pass XML unescaping via `quick_xml::escape::unescape` (H7).
/// - Preserves valid `XLDAPR` `cm` bindings; strips only non-array or dangling `cm` (H1).
/// - Strict single-argument `ROW(INDIRECT(a&":"&b))` lowering on exact sub-span (H2).
fn sanitize_worksheet_xml(
    sheet_name: &str,
    xml: &str,
    lenient: bool,
    valid_xldapr_cms: &HashSet<u32>,
    has_legacy_evidence: bool,
) -> Result<SheetSanitizeOut> {
    let mut reader = Reader::from_str(xml);
    reader.config_mut().trim_text(false);

    let mut dim_span: Option<(usize, usize, String)> = None;
    let mut cur_dim_start: Option<(usize, String)> = None;
    let mut sheet_data_inner_start: Option<usize> = None;
    let mut sheet_data_inner_end: Option<usize> = None;

    let mut rows: Vec<ParsedRowSpan> = Vec::new();
    let mut cur_row: Option<ParsedRowSpan> = None;
    let mut implicit_row_counter: u32 = 0;
    let mut implicit_col_counter: u32 = 0;

    let mut cur_cell: Option<ParsedCellSpan> = None;
    let mut in_v = false;
    let mut v_text_buf = String::new();
    let mut unknown_sheetdata_children = false;

    loop {
        let pos_before = reader.buffer_position() as usize;
        match reader.read_event() {
            Ok(Event::Start(ref e)) => {
                let pos_after = reader.buffer_position() as usize;
                let tag_start = event_tag_start(xml, pos_before);
                let local = e.local_name();
                match local.as_ref() {
                    b"dimension" => {
                        if let Some(r) = attr_value_str(e, b"ref") {
                            cur_dim_start = Some((tag_start, r));
                        }
                    }
                    b"sheetData" => {
                        sheet_data_inner_start = Some(pos_after);
                    }
                    b"row" if sheet_data_inner_start.is_some() && sheet_data_inner_end.is_none() => {
                        let r_num = attr_value_str(e, b"r")
                            .and_then(|s| s.parse::<u32>().ok())
                            .unwrap_or(implicit_row_counter + 1);
                        implicit_row_counter = r_num;
                        implicit_col_counter = 0;
                        cur_row = Some(ParsedRowSpan {
                            start: tag_start,
                            end: pos_after,
                            row_num: r_num,
                            cells: Vec::new(),
                        });
                    }
                    b"c" if cur_row.is_some() => {
                        let row_num = cur_row.as_ref().unwrap().row_num;
                        let r_attr = attr_value_str(e, b"r");
                        let (r, c, a1) = if let Some(ref tok) = r_attr {
                            if let Some((pr, pc)) = parse_a1(tok) {
                                implicit_col_counter = pc;
                                (pr, pc, tok.clone())
                            } else {
                                implicit_col_counter += 1;
                                (row_num, implicit_col_counter, format_a1(row_num, implicit_col_counter))
                            }
                        } else {
                            implicit_col_counter += 1;
                            (row_num, implicit_col_counter, format_a1(row_num, implicit_col_counter))
                        };
                        let qname = String::from_utf8_lossy(e.name().as_ref()).into_owned();
                        let prefix = qname
                            .split_once(':')
                            .map(|(p, _)| format!("{p}:"))
                            .unwrap_or_default();
                        let cell_type = attr_value_str(e, b"t");
                        let cm_raw = attr_value_str(e, b"cm");
                        let has_cm_attr = cm_raw.is_some();
                        let cm = cm_raw.and_then(|s| s.parse::<u32>().ok()).filter(|&n| n > 0);
                        cur_cell = Some(ParsedCellSpan {
                            start: tag_start,
                            end: pos_after,
                            open_end: pos_after,
                            row: r,
                            col: c,
                            a1,
                            prefix,
                            cell_type,
                            has_cm_attr,
                            cm,
                            f_span: None,
                            f_open_end: None,
                            f_text_span: None,
                            f_is_empty: false,
                            f_type: None,
                            f_ref: None,
                            f_shared_si: None,
                            v_has_nonempty: false,
                            v_is_non_integer: false,
                        });
                    }
                    b"f" if cur_cell.is_some() => {
                        if let Some(ref mut cell) = cur_cell {
                            cell.f_span = Some((tag_start, pos_after));
                            cell.f_open_end = Some(pos_after);
                            cell.f_text_span = Some((pos_after, pos_after));
                            cell.f_is_empty = false;
                            cell.f_type = attr_value_str(e, b"t");
                            cell.f_ref = attr_value_str(e, b"ref");
                            cell.f_shared_si =
                                attr_value_str(e, b"si").and_then(|s| s.trim().parse::<u32>().ok());
                        }
                    }
                    b"v" if cur_cell.is_some() => {
                        in_v = true;
                        v_text_buf.clear();
                    }
                    _ => {
                        if sheet_data_inner_start.is_some()
                            && sheet_data_inner_end.is_none()
                            && cur_row.is_none()
                        {
                            unknown_sheetdata_children = true;
                        }
                    }
                }
            }
            Ok(Event::Empty(ref e)) => {
                let pos_after = reader.buffer_position() as usize;
                let tag_start = event_tag_start(xml, pos_before);
                let local = e.local_name();
                match local.as_ref() {
                    b"dimension" => {
                        if let Some(r) = attr_value_str(e, b"ref") {
                            dim_span = Some((tag_start, pos_after, r));
                        }
                    }
                    b"row" if sheet_data_inner_start.is_some() && sheet_data_inner_end.is_none() => {
                        let r_num = attr_value_str(e, b"r")
                            .and_then(|s| s.parse::<u32>().ok())
                            .unwrap_or(implicit_row_counter + 1);
                        implicit_row_counter = r_num;
                        rows.push(ParsedRowSpan {
                            start: tag_start,
                            end: pos_after,
                            row_num: r_num,
                            cells: Vec::new(),
                        });
                    }
                    b"c" if cur_row.is_some() => {
                        let row_num = cur_row.as_ref().unwrap().row_num;
                        let r_attr = attr_value_str(e, b"r");
                        let (r, c, a1) = if let Some(ref tok) = r_attr {
                            if let Some((pr, pc)) = parse_a1(tok) {
                                implicit_col_counter = pc;
                                (pr, pc, tok.clone())
                            } else {
                                implicit_col_counter += 1;
                                (row_num, implicit_col_counter, format_a1(row_num, implicit_col_counter))
                            }
                        } else {
                            implicit_col_counter += 1;
                            (row_num, implicit_col_counter, format_a1(row_num, implicit_col_counter))
                        };
                        let qname = String::from_utf8_lossy(e.name().as_ref()).into_owned();
                        let prefix = qname
                            .split_once(':')
                            .map(|(p, _)| format!("{p}:"))
                            .unwrap_or_default();
                        let cell_type = attr_value_str(e, b"t");
                        let cm_raw = attr_value_str(e, b"cm");
                        let has_cm_attr = cm_raw.is_some();
                        let cm = cm_raw.and_then(|s| s.parse::<u32>().ok()).filter(|&n| n > 0);
                        cur_row.as_mut().unwrap().cells.push(ParsedCellSpan {
                            start: tag_start,
                            end: pos_after,
                            open_end: pos_after,
                            row: r,
                            col: c,
                            a1,
                            prefix,
                            cell_type,
                            has_cm_attr,
                            cm,
                            f_span: None,
                            f_open_end: None,
                            f_text_span: None,
                            f_is_empty: false,
                            f_type: None,
                            f_ref: None,
                            f_shared_si: None,
                            v_has_nonempty: false,
                            v_is_non_integer: false,
                        });
                    }
                    b"f" if cur_cell.is_some() => {
                        if let Some(ref mut cell) = cur_cell {
                            cell.f_span = Some((tag_start, pos_after));
                            cell.f_open_end = Some(pos_after);
                            cell.f_text_span = None;
                            cell.f_is_empty = true;
                            cell.f_type = attr_value_str(e, b"t");
                            cell.f_ref = attr_value_str(e, b"ref");
                            cell.f_shared_si =
                                attr_value_str(e, b"si").and_then(|s| s.trim().parse::<u32>().ok());
                        }
                    }
                    _ => {
                        if sheet_data_inner_start.is_some()
                            && sheet_data_inner_end.is_none()
                            && cur_row.is_none()
                        {
                            unknown_sheetdata_children = true;
                        }
                    }
                }
            }
            Ok(Event::Text(ref t)) => {
                if in_v {
                    if let Ok(dec) = t.unescape() {
                        v_text_buf.push_str(&dec);
                    }
                }
            }
            Ok(Event::End(ref e)) => {
                let pos_after = reader.buffer_position() as usize;
                let end_tag_start = event_tag_start(xml, pos_before);
                let local = e.local_name();
                match local.as_ref() {
                    b"dimension" => {
                        if let Some((ds, r)) = cur_dim_start.take() {
                            dim_span = Some((ds, pos_after, r));
                        }
                    }
                    b"sheetData" => {
                        sheet_data_inner_end = Some(end_tag_start);
                    }
                    b"row" => {
                        if let Some(mut r) = cur_row.take() {
                            r.end = pos_after;
                            rows.push(r);
                        }
                    }
                    b"c" => {
                        if let Some(mut c) = cur_cell.take() {
                            c.end = pos_after;
                            if let Some(ref mut r) = cur_row {
                                r.cells.push(c);
                            }
                        }
                        in_v = false;
                    }
                    b"f" => {
                        if let Some(ref mut c) = cur_cell {
                            if let Some((fs, _)) = c.f_span {
                                c.f_span = Some((fs, pos_after));
                            }
                            if let Some((ts, _)) = c.f_text_span {
                                c.f_text_span = Some((ts, end_tag_start));
                                if xml[ts..end_tag_start].trim().is_empty() {
                                    c.f_is_empty = true;
                                }
                            }
                        }
                    }
                    b"v" => {
                        if in_v {
                            if let Some(ref mut c) = cur_cell {
                                let trimmed = v_text_buf.trim();
                                if !trimmed.is_empty() {
                                    c.v_has_nonempty = true;
                                    if trimmed.parse::<i64>().ok().is_none_or(|n| !(1..=1_048_576).contains(&n)) {
                                        c.v_is_non_integer = true;
                                    }
                                }
                            }
                        }
                        in_v = false;
                    }
                    _ => {}
                }
            }
            Ok(Event::Eof) => break,
            Err(err) => {
                bail!("malformed XML in worksheet '{sheet_name}': {err}");
            }
            _ => {}
        }
    }

    if sheet_data_inner_start.is_some() && sheet_data_inner_end.is_none() {
        bail!("truncated <sheetData> (missing closing </sheetData>) in worksheet '{sheet_name}'");
    }

    let mut auto_heals = Vec::new();
    let mut defects = Vec::new();
    let mut excluded_unparseable = Vec::new();
    let mut excluded_without_cache = Vec::new();
    let mut original_indirect_formulas = HashMap::new();
    let mut original_excluded_cells = HashMap::new();
    let mut any_cm_remaining = false;
    let mut needs_array_row_col_ext = false;

    // 2. Check F3 (duplicate / out-of-order rows — BOTH checked independently, M1!)
    let mut seen_rows: HashSet<u32> = HashSet::new();
    let mut dup_row_nums: BTreeSet<u32> = BTreeSet::new();
    let mut out_of_order_rows: Vec<u32> = Vec::new();
    let mut max_seen_row: u32 = 0;

    for r in &rows {
        if !seen_rows.insert(r.row_num) {
            dup_row_nums.insert(r.row_num);
        }
        if r.row_num < max_seen_row {
            out_of_order_rows.push(r.row_num);
        } else {
            max_seen_row = r.row_num;
        }
    }

    if !dup_row_nums.is_empty() {
        let first_dup = *dup_row_nums.iter().next().unwrap();
        let all_locs: Vec<String> = dup_row_nums
            .iter()
            .take(200)
            .map(|r| format!("row {r}"))
            .collect();
        let sample = all_locs.iter().take(5).cloned().collect::<Vec<_>>().join(", ");
        defects.push(PreflightDefect {
            kind: "duplicate_row".into(),
            severity: "error".into(),
            sheet: sheet_name.to_string(),
            location: format!("row {first_dup}"),
            count: dup_row_nums.len(),
            affected_locations: all_locs,
            char_offset: None,
            formula: None,
            message: format!(
                "Duplicate <row> element(s) in sheet '{}' ({}; {} unique duplicate row number(s))",
                sheet_name,
                sample,
                dup_row_nums.len()
            ),
            suggestion: Some(
                "Run with `--lenient` to keep the last occurrence of each duplicate row (matching LibreOffice/openpyxl).".into(),
            ),
        });
    }
    if !out_of_order_rows.is_empty() {
        let first_ooo = out_of_order_rows[0];
        let all_locs: Vec<String> = out_of_order_rows
            .iter()
            .take(200)
            .map(|r| format!("row {r}"))
            .collect();
        defects.push(PreflightDefect {
            kind: "out_of_order_row".into(),
            severity: "error".into(),
            sheet: sheet_name.to_string(),
            location: format!("row {first_ooo}"),
            count: out_of_order_rows.len(),
            affected_locations: all_locs,
            char_offset: None,
            formula: None,
            message: format!(
                "Non-increasing <row> order in sheet '{}' (first out-of-order row: {})",
                sheet_name, first_ooo
            ),
            suggestion: Some(
                "Run with `--lenient` to sort rows into ascending order.".into(),
            ),
        });
    }

    let need_row_rebuild =
        lenient && (!dup_row_nums.is_empty() || !out_of_order_rows.is_empty()) && !unknown_sheetdata_children;
    let effective_row_indices: Vec<usize> = if need_row_rebuild {
        let mut last_idx_by_row: BTreeMap<u32, usize> = BTreeMap::new();
        for (idx, r) in rows.iter().enumerate() {
            last_idx_by_row.insert(r.row_num, idx);
        }
        last_idx_by_row.into_values().collect()
    } else {
        (0..rows.len()).collect()
    };

    // 3. First pass over effective cells:
    //    (a) detect broken shared-formula anchors (numeric si, H6 + Blocker 8)
    //    (b) build PROVEN integer-row cell set (Item 2): ONLY cells whose stored type is numeric
    //        (not s/str/inlineStr/b/e) AND whose `<v>` parses as an integer in 1..=1_048_576!
    //        F5 lowering ONLY lowers endpoints that are proven integer literals or proven integer cells.
    let mut broken_shared_anchors: HashMap<u32, String> = HashMap::new();
    let mut excluded_shared_followers_by_anchor: HashMap<String, Vec<String>> = HashMap::new();
    let mut proven_integer_cells: HashSet<(u32, u32)> = HashSet::new();
    for &ridx in &effective_row_indices {
        for cell in &rows[ridx].cells {
            let is_numeric_type = matches!(cell.cell_type.as_deref(), None | Some("n"));
            // NEVER trust a formula cell's cached `<v>` as static proof (cached `<v>1</v>` can be stale on `="A1"`!)
            if cell.f_span.is_none()
                && is_numeric_type
                && cell.v_has_nonempty
                && !cell.v_is_non_integer
            {
                proven_integer_cells.insert((cell.row, cell.col));
            }
            if cell.f_type.as_deref() == Some("shared") && !cell.f_is_empty {
                if let (Some((ts, te)), Some(si)) = (cell.f_text_span, cell.f_shared_si) {
                    let raw_f = &xml[ts..te];
                    let decoded = unescape_xml_once(raw_f);
                    if !decoded.trim().is_empty() && validate_formula_strict(&decoded).is_err() {
                        broken_shared_anchors.insert(si, cell.a1.clone());
                    }
                }
            }
        }
    }

    // 4. Inspect every cell in effective rows
    let mut min_r = u32::MAX;
    let mut min_c = u32::MAX;
    let mut max_r = 0u32;
    let mut max_c = 0u32;

    let mut cm_fixed_count = 0usize;
    let mut indirect_rewritten_count = 0usize;

    #[derive(Default)]
    struct FormulaDefectGroup {
        first_a1: String,
        first_offset: usize,
        first_formula: String,
        message: String,
        suggestion: Option<String>,
        locations: Vec<String>,
        count: usize,
    }
    let mut formula_defect_groups: BTreeMap<String, FormulaDefectGroup> = BTreeMap::new();
    let mut per_row_patches: HashMap<usize, Vec<(usize, usize, String)>> = HashMap::new();

    for &ridx in &effective_row_indices {
        for cell in &rows[ridx].cells {
            min_r = min_r.min(cell.row);
            min_c = min_c.min(cell.col);
            max_r = max_r.max(cell.row);
            max_c = max_c.max(cell.col);

            let is_valid_array_anchor = cell.f_type.as_deref() == Some("array")
                && cell.f_text_span.is_some_and(|(ts, te)| !xml[ts..te].trim().is_empty())
                && cell.f_ref.as_deref().is_some_and(|rref| {
                    let (r1, c1, _, _) = parse_dimension_bounds(rref);
                    (r1, c1) == (cell.row, cell.col)
                });
            let cm_is_valid_xldapr = cell
                .cm
                .is_some_and(|n| is_valid_array_anchor && valid_xldapr_cms.contains(&n));

            if cell.has_cm_attr && cm_is_valid_xldapr {
                any_cm_remaining = true;
            }
            let strip_cm_here = cell.has_cm_attr && !cm_is_valid_xldapr;

            let mut is_broken_formula = false;
            let mut broken_diag: Option<FormulaErrorDiag> = None;

            if cell.f_span.is_some() {
                if cell.f_type.as_deref() == Some("shared")
                    && cell.f_is_empty
                    && let Some(si) = cell.f_shared_si
                    && let Some(anchor_a1) = broken_shared_anchors.get(&si)
                {
                    is_broken_formula = true;
                    if lenient {
                        excluded_shared_followers_by_anchor
                            .entry(anchor_a1.clone())
                            .or_default()
                            .push(cell.a1.clone());
                    }
                    broken_diag = Some(FormulaErrorDiag {
                        char_offset: 0,
                        message: format!(
                            "Shared formula follower of unparseable shared family si={si}"
                        ),
                        suggestion: Some(
                            "Fix the shared formula anchor or run with `--lenient` to keep cached values.".into(),
                        ),
                        formula_text: format!("<shared si={si}>"),
                    });
                } else if let Some((ts, te)) = cell.f_text_span {
                    let raw_f = &xml[ts..te];
                    let decoded = unescape_xml_once(raw_f);
                    if !decoded.trim().is_empty() {
                        if let Err(diag) = validate_formula_strict(&decoded) {
                            is_broken_formula = true;
                            broken_diag = Some(diag);
                        } else {
                            // Never lower F5 on shared formulas (`t="shared"`): proving integer endpoints
                            // on the anchor does not prove translated relative endpoints on followers, AND
                            // shared formulas use Excel legacy implicit intersection (`@ROW`).
                            // For ordinary non-array cells in workbooks with legacy evidence (`calcChain.xml`
                            // or `XLDAPR`), only lower inside array-forcing calls like `SUMPRODUCT(...)`.
                            let require_array_context =
                                has_legacy_evidence && cell.f_type.as_deref() != Some("array");
                            let lowered = if cell.f_type.as_deref() == Some("shared") {
                                None
                            } else {
                                lower_row_indirect_exact_span(
                                    raw_f,
                                    &decoded,
                                    &proven_integer_cells,
                                    require_array_context,
                                )
                            };
                            let effective_formula_for_scan = lowered
                                .as_ref()
                                .map(|(_, dec)| dec.as_str())
                                .unwrap_or(decoded.as_str());

                            if formula_uses_row_or_column(effective_formula_for_scan) {
                                needs_array_row_col_ext = true;
                            }

                            if strip_cm_here || lowered.is_some() {
                                let row_patches = per_row_patches.entry(ridx).or_default();
                                if strip_cm_here {
                                    cm_fixed_count += 1;
                                    let open_str = &xml[cell.start..cell.open_end];
                                    let cleaned_open = strip_attr(open_str, "cm");
                                    row_patches.push((cell.start, cell.open_end, cleaned_open));
                                }
                                if let Some((new_raw_inner, _)) = lowered {
                                    indirect_rewritten_count += 1;
                                    // Blocker 5 & 7: store ONLY inner formula text, and patch ONLY
                                    // the inner text span (preserving `<x:f ...>` and `</x:f>`!)
                                    original_indirect_formulas
                                        .insert(cell.a1.clone(), raw_f.to_string());
                                    row_patches.push((ts, te, new_raw_inner));
                                }
                            }
                        }
                    } else if strip_cm_here {
                        cm_fixed_count += 1;
                        let open_str = &xml[cell.start..cell.open_end];
                        let cleaned_open = strip_attr(open_str, "cm");
                        per_row_patches
                            .entry(ridx)
                            .or_default()
                            .push((cell.start, cell.open_end, cleaned_open));
                    }
                } else if strip_cm_here {
                    cm_fixed_count += 1;
                    let open_str = &xml[cell.start..cell.open_end];
                    let cleaned_open = strip_attr(open_str, "cm");
                    per_row_patches
                        .entry(ridx)
                        .or_default()
                        .push((cell.start, cell.open_end, cleaned_open));
                }
            } else if strip_cm_here {
                cm_fixed_count += 1;
                let open_str = &xml[cell.start..cell.open_end];
                let cleaned_open = strip_attr(open_str, "cm");
                per_row_patches
                    .entry(ridx)
                    .or_default()
                    .push((cell.start, cell.open_end, cleaned_open));
            }

            if is_broken_formula {
                if let Some(diag) = broken_diag {
                    let key = format!("{}|{}", diag.message, diag.suggestion.as_deref().unwrap_or(""));
                    let grp = formula_defect_groups.entry(key).or_insert_with(|| {
                        FormulaDefectGroup {
                            first_a1: cell.a1.clone(),
                            first_offset: diag.char_offset,
                            first_formula: diag.formula_text.clone(),
                            message: diag.message.clone(),
                            suggestion: diag.suggestion.clone(),
                            locations: Vec::new(),
                            count: 0,
                        }
                    });
                    grp.count += 1;
                    if grp.locations.len() < 200 {
                        grp.locations.push(format!("{sheet_name}!{}", cell.a1));
                    }
                }

                if lenient {
                    excluded_unparseable.push((cell.row, cell.col));
                    original_excluded_cells
                        .insert(cell.a1.clone(), xml[cell.start..cell.end].to_string());
                    let mut open_str = strip_attr(&xml[cell.start..cell.open_end], "cm");
                    let replacement = if cell.v_has_nonempty {
                        let (fs, fe) = cell.f_span.unwrap();
                        let mut cell_rebuilt = String::new();
                        cell_rebuilt.push_str(&open_str);
                        cell_rebuilt.push_str(&xml[cell.open_end..fs]);
                        cell_rebuilt.push_str(&xml[fe..cell.end]);
                        cell_rebuilt
                    } else {
                        // C5 + Blocker 7 FIX: Unparseable formula with NO cached value -> inject
                        // explicit `#VALUE!` using the cell's exact namespace prefix!
                        excluded_without_cache.push((cell.row, cell.col));
                        open_str = set_or_replace_attr(&open_str, "t", "e");
                        let pfx = &cell.prefix;
                        format!("{open_str}<{pfx}v>#VALUE!</{pfx}v></{pfx}c>")
                    };
                    per_row_patches
                        .entry(ridx)
                        .or_default()
                        .push((cell.start, cell.end, replacement));
                }
            }
        }
    }

    for grp in formula_defect_groups.into_values() {
        defects.push(PreflightDefect {
            kind: "unparseable_formula".into(),
            severity: "error".into(),
            sheet: sheet_name.to_string(),
            location: format!("{sheet_name}!{}", grp.first_a1),
            count: grp.count,
            affected_locations: grp.locations,
            char_offset: Some(grp.first_offset),
            formula: Some(grp.first_formula),
            message: format!(
                "{} ({} unparseable formula cell(s) in '{}', first at {})",
                grp.message, grp.count, sheet_name, grp.first_a1
            ),
            suggestion: grp.suggestion,
        });
    }

    if cm_fixed_count > 0 {
        auto_heals.push(AutoHealNote {
            kind: "cm_non_array_or_dangling".into(),
            sheet: sheet_name.to_string(),
            count: cm_fixed_count,
            detail: format!(
                "Stripped non-array or dangling `cm` cell-metadata attribute from {cm_fixed_count} cell(s) while preserving valid XLDAPR dynamic-array bindings."
            ),
        });
    }
    if indirect_rewritten_count > 0 {
        auto_heals.push(AutoHealNote {
            kind: "row_indirect_lowered".into(),
            sheet: sheet_name.to_string(),
            count: indirect_rewritten_count,
            detail: format!(
                "Lowered {indirect_rewritten_count} numeric ROW(INDIRECT(a&\":\"&b)) formula(s) to non-volatile SEQUENCE(...) in memory (original <f> preserved verbatim on disk)."
            ),
        });
    }

    // 5. Check F2 (stale <dimension>)
    let mut new_dim_patch: Option<(usize, usize, String)> = None;
    if let Some((ds, de, ref declared_ref)) = dim_span {
        if max_r > 0 && max_c > 0 {
            let (d_min_r, d_min_c, d_max_r, d_max_c) = parse_dimension_bounds(declared_ref);
            if min_r < d_min_r || min_c < d_min_c || max_r > d_max_r || max_c > d_max_c {
                let nr_min = min_r.min(d_min_r);
                let nc_min = min_c.min(d_min_c);
                let nr_max = max_r.max(d_max_r);
                let nc_max = max_c.max(d_max_c);
                let new_ref = format!("{}:{}", format_a1(nr_min, nc_min), format_a1(nr_max, nc_max));
                let orig_dim_xml = &xml[ds..de];
                let patched_dim = replace_ref_attr_preserving_tag(orig_dim_xml, &new_ref);
                new_dim_patch = Some((ds, de, patched_dim));
                auto_heals.push(AutoHealNote {
                    kind: "stale_dimension".into(),
                    sheet: sheet_name.to_string(),
                    count: 1,
                    detail: format!(
                        "Expanded stale <dimension ref=\"{declared_ref}\"/> to \"{new_ref}\" to cover all cells present."
                    ),
                });
            }
        }
    }

    // 6. Materialize rewritten sheet XML only if needed
    let any_cell_patches = !per_row_patches.is_empty();
    let rewritten_xml = if !need_row_rebuild && !any_cell_patches && new_dim_patch.is_none() {
        None
    } else if !need_row_rebuild {
        let mut all_patches: Vec<(usize, usize, String)> = Vec::new();
        if let Some(dp) = new_dim_patch {
            all_patches.push(dp);
        }
        for (_, rps) in per_row_patches {
            all_patches.extend(rps);
        }
        Some(apply_byte_patches(xml, all_patches))
    } else {
        let sd_start = sheet_data_inner_start.ok_or_else(|| {
            anyhow::anyhow!("missing <sheetData> while rebuilding rows in '{sheet_name}'")
        })?;
        let sd_end = sheet_data_inner_end.ok_or_else(|| {
            anyhow::anyhow!("truncated </sheetData> while rebuilding rows in '{sheet_name}'")
        })?;
        let mut rebuilt_rows = String::with_capacity(sd_end.saturating_sub(sd_start) + 256);
        for &ridx in &effective_row_indices {
            let row = &rows[ridx];
            if let Some(rps) = per_row_patches.remove(&ridx) {
                let rel_patches: Vec<(usize, usize, String)> = rps
                    .into_iter()
                    .map(|(s, e, rep)| (s - row.start, e - row.start, rep))
                    .collect();
                rebuilt_rows.push_str(&apply_byte_patches(&xml[row.start..row.end], rel_patches));
            } else {
                rebuilt_rows.push_str(&xml[row.start..row.end]);
            }
        }
        let mut top_patches = vec![(sd_start, sd_end, rebuilt_rows)];
        if let Some(dp) = new_dim_patch {
            top_patches.push(dp);
        }
        Some(apply_byte_patches(xml, top_patches))
    };

    Ok(SheetSanitizeOut {
        rewritten_xml,
        auto_heals,
        defects,
        excluded_unparseable,
        excluded_without_cache,
        original_indirect_formulas,
        original_excluded_cells,
        excluded_shared_followers_by_anchor,
        any_cm_remaining,
        needs_array_row_col_ext,
    })
}

fn replace_ref_attr_preserving_tag(dim_xml: &str, new_ref: &str) -> String {
    let bytes = dim_xml.as_bytes();
    let mut i = 0;
    while i + 4 < bytes.len() {
        if matches!(bytes[i], b' ' | b'\t' | b'\n' | b'\r')
            && bytes[i + 1..].starts_with(b"ref")
        {
            let mut j = i + 4;
            while j < bytes.len() && matches!(bytes[j], b' ' | b'\t' | b'\n' | b'\r') {
                j += 1;
            }
            if bytes.get(j) == Some(&b'=') {
                j += 1;
                while j < bytes.len() && matches!(bytes[j], b' ' | b'\t' | b'\n' | b'\r') {
                    j += 1;
                }
                if let Some(&q) = bytes.get(j)
                    && (q == b'"' || q == b'\'')
                    && let Some(rel_end) = bytes[j + 1..].iter().position(|&c| c == q)
                {
                    let val_end = j + 1 + rel_end;
                    return format!("{}{}{}", &dim_xml[..j + 1], new_ref, &dim_xml[val_end..]);
                }
            }
        }
        i += 1;
    }
    dim_xml.to_string()
}

fn parse_dimension_bounds(dim_ref: &str) -> (u32, u32, u32, u32) {
    if let Some((a, b)) = dim_ref.split_once(':') {
        let (r1, c1) = parse_a1(a).unwrap_or((1, 1));
        let (r2, c2) = parse_a1(b).unwrap_or((r1, c1));
        (r1.min(r2), c1.min(c2), r1.max(r2), c1.max(c2))
    } else if let Some((r, c)) = parse_a1(dim_ref) {
        (r, c, r, c)
    } else {
        (1, 1, 1, 1)
    }
}

/// Blocker 7 / M4 fix: whitespace- and quote-tolerant XML attribute remover (handles `t = "n"`, `t='str'`, `\nt="n"`).
pub(crate) fn strip_xml_attr_span_aware(open_tag: &str, attr_name: &str) -> String {
    strip_attr(open_tag, attr_name)
}

fn strip_attr(open_tag: &str, attr_name: &str) -> String {
    let bytes = open_tag.as_bytes();
    let name_bytes = attr_name.as_bytes();
    let mut i = 0;
    while i + name_bytes.len() + 2 < bytes.len() {
        if matches!(bytes[i], b' ' | b'\t' | b'\n' | b'\r')
            && bytes[i + 1..].starts_with(name_bytes)
        {
            let mut j = i + 1 + name_bytes.len();
            while j < bytes.len() && matches!(bytes[j], b' ' | b'\t' | b'\n' | b'\r') {
                j += 1;
            }
            if bytes.get(j) == Some(&b'=') {
                j += 1;
                while j < bytes.len() && matches!(bytes[j], b' ' | b'\t' | b'\n' | b'\r') {
                    j += 1;
                }
                if let Some(&q) = bytes.get(j)
                    && (q == b'"' || q == b'\'')
                    && let Some(rel_end) = bytes[j + 1..].iter().position(|&c| c == q)
                {
                    let end = j + 1 + rel_end + 1;
                    return format!("{}{}", &open_tag[..i], &open_tag[end..]);
                }
            }
        }
        i += 1;
    }
    open_tag.to_string()
}

fn set_or_replace_attr(open_tag: &str, attr_name: &str, value: &str) -> String {
    let stripped = strip_attr(open_tag, attr_name);
    if let Some(prefix) = stripped.strip_suffix("/>") {
        format!("{prefix} {attr_name}=\"{value}\"/>")
    } else if let Some(prefix) = stripped.strip_suffix('>') {
        format!("{prefix} {attr_name}=\"{value}\">")
    } else {
        stripped
    }
}

#[derive(Debug, Clone)]
struct FormulaErrorDiag {
    char_offset: usize,
    message: String,
    suggestion: Option<String>,
    formula_text: String,
}

/// Validate a decoded formula using the REAL `formualizer_parse::parser::parse` engine parser (H6),
/// enriched with exact UTF-8 character offset and parenthesis repair hints.
fn validate_formula_strict(formula: &str) -> std::result::Result<(), FormulaErrorDiag> {
    let trimmed = formula.trim();
    if trimmed.is_empty() {
        return Ok(());
    }
    let with_eq = if trimmed.starts_with('=') {
        trimmed.to_string()
    } else {
        format!("={trimmed}")
    };

    if formualizer_parse::parser::parse(&with_eq).is_ok() {
        return Ok(());
    }

    if let Some((char_offset, msg, sug)) = diagnose_delimiter_balance(formula) {
        return Err(FormulaErrorDiag {
            char_offset,
            message: msg,
            suggestion: sug,
            formula_text: formula.to_string(),
        });
    }

    let err = formualizer_parse::parser::parse(&with_eq).unwrap_err();
    let err_str = err.to_string();
    let char_offset = extract_parser_byte_pos(&err_str)
        .map(|bpos| {
            let adj = if trimmed.starts_with('=') {
                bpos
            } else {
                bpos.saturating_sub(1)
            };
            byte_offset_to_char_offset(formula, adj)
        })
        .unwrap_or(0);

    Err(FormulaErrorDiag {
        char_offset,
        message: format!("Syntax error: {err_str}"),
        suggestion: Some(
            "Fix the formula syntax or run with `--lenient` to keep cached values and exclude broken formulas from recalculation.".into(),
        ),
        formula_text: formula.to_string(),
    })
}

fn extract_parser_byte_pos(err_msg: &str) -> Option<usize> {
    let marker = "position ";
    let idx = err_msg.find(marker)?;
    let rest = &err_msg[idx + marker.len()..];
    let digits: String = rest.chars().take_while(|c| c.is_ascii_digit()).collect();
    digits.parse::<usize>().ok()
}

fn byte_offset_to_char_offset(s: &str, byte_off: usize) -> usize {
    let clamped = byte_off.min(s.len());
    let mut b = clamped;
    while b > 0 && !s.is_char_boundary(b) {
        b -= 1;
    }
    s[..b].chars().count()
}

fn diagnose_delimiter_balance(formula: &str) -> Option<(usize, String, Option<String>)> {
    let chars: Vec<char> = formula.chars().collect();
    let n = chars.len();
    let mut i = 0usize;
    let mut in_str = false;
    let mut str_start_char = 0usize;
    let mut in_quoted_sheet = false;
    let mut bracket_depth: usize = 0;
    let mut paren_stack: Vec<usize> = Vec::new();

    while i < n {
        let ch = chars[i];
        if in_str {
            if ch == '"' {
                if i + 1 < n && chars[i + 1] == '"' {
                    i += 2;
                    continue;
                }
                in_str = false;
            }
            i += 1;
            continue;
        }
        if in_quoted_sheet {
            if ch == '\'' {
                if i + 1 < n && chars[i + 1] == '\'' {
                    i += 2;
                    continue;
                }
                in_quoted_sheet = false;
            }
            i += 1;
            continue;
        }
        if bracket_depth > 0 {
            if ch == '[' {
                bracket_depth += 1;
            } else if ch == ']' {
                bracket_depth -= 1;
            }
            i += 1;
            continue;
        }

        match ch {
            '"' => {
                in_str = true;
                str_start_char = i;
            }
            '\'' => {
                in_quoted_sheet = true;
            }
            '[' => {
                bracket_depth = 1;
            }
            '(' => paren_stack.push(i),
            ')' => {
                if paren_stack.pop().is_none() {
                    return Some((
                        i,
                        "Unmatched closing parenthesis ')'".into(),
                        Some("Remove the extra closing parenthesis ')'.".into()),
                    ));
                }
            }
            _ => {}
        }
        i += 1;
    }

    if in_str {
        return Some((
            str_start_char,
            "Unterminated string literal".into(),
            Some("Close the string literal with '\"'.".into()),
        ));
    }
    if !paren_stack.is_empty() {
        let missing = paren_stack.len();
        let closing = ")".repeat(missing);
        let plural = if missing == 1 {
            "parenthesis"
        } else {
            "parentheses"
        };
        return Some((
            n,
            format!("Unmatched opening parenthesis (missing {missing} closing ')')"),
            Some(format!(
                "Append {missing} closing {plural} '{closing}' — or run with `--lenient` to keep cached values and exclude broken formulas from recalculation."
            )),
        ));
    }
    None
}

fn formula_uses_row_or_column(formula: &str) -> bool {
    let bytes = formula.as_bytes();
    let n = bytes.len();
    let mut i = 0;
    let mut in_str = false;
    let mut in_sq = false;
    while i < n {
        let b = bytes[i];
        if in_str {
            if b == b'"' {
                if i + 1 < n && bytes[i + 1] == b'"' {
                    i += 2;
                    continue;
                }
                in_str = false;
            }
            i += 1;
            continue;
        }
        if in_sq {
            if b == b'\'' {
                if i + 1 < n && bytes[i + 1] == b'\'' {
                    i += 2;
                    continue;
                }
                in_sq = false;
            }
            i += 1;
            continue;
        }
        if b == b'"' {
            in_str = true;
            i += 1;
            continue;
        }
        if b == b'\'' {
            in_sq = true;
            i += 1;
            continue;
        }
        let prev_ok = i == 0 || !is_ident_byte(bytes[i - 1]);
        if prev_ok {
            for kw in [b"ROW".as_slice(), b"COLUMN".as_slice()] {
                if i + kw.len() < n && bytes[i..i + kw.len()].eq_ignore_ascii_case(kw) {
                    let mut j = i + kw.len();
                    while j < n && bytes[j].is_ascii_whitespace() {
                        j += 1;
                    }
                    if j < n && bytes[j] == b'(' {
                        return true;
                    }
                }
            }
        }
        i += 1;
    }
    false
}

/// Return true if byte position `target_pos` in `raw_xml_f` lies inside a proven array-forcing
/// `SUMPRODUCT(...)` context with NO intervening function that overrides array context back to
/// value/reference class (matching Excel BIFF token classes / Formualizer `legacy_formula.rs`:
/// e.g. `TRANSPOSE` and `VLOOKUP` force value-class implicit intersection even inside `SUMPRODUCT`,
/// whereas bare grouping parens and elementwise functions like `WEEKDAY`, `ABS`, `INT` preserve
/// array context).
fn is_inside_array_forcing_call(raw_xml_f: &str, target_pos: usize) -> bool {
    const ELEMENTWISE_ARRAY_SAFE: &[&[u8]] = &[
        b"WEEKDAY",
        b"DATE",
        b"DAY",
        b"MONTH",
        b"YEAR",
        b"ABS",
        b"INT",
        b"ROUND",
        b"ROUNDDOWN",
        b"ROUNDUP",
        b"SIGN",
        b"MOD",
        b"SQRT",
        b"LEN",
        b"NOT",
        b"VALUE",
        b"ISNUMBER",
        b"ISTEXT",
        b"ISERROR",
        b"ISNA",
    ];
    let bytes = raw_xml_f.as_bytes();
    let limit = target_pos.min(bytes.len());
    let mut i = 0usize;
    let mut in_str = false;
    let mut in_sq = false;
    let mut open_stack: Vec<Option<&[u8]>> = Vec::new();
    while i < limit {
        if !in_sq {
            if let Some(q_len) = xml_quote_entity_len(&bytes[i..limit]) {
                in_str = !in_str;
                i += q_len;
                continue;
            }
        }
        let b = bytes[i];
        if !in_sq && b == b'"' {
            if in_str && i + 1 < limit && bytes[i + 1] == b'"' {
                i += 2;
                continue;
            }
            in_str = !in_str;
            i += 1;
            continue;
        }
        if !in_str && b == b'\'' {
            if in_sq && i + 1 < limit && bytes[i + 1] == b'\'' {
                i += 2;
                continue;
            }
            in_sq = !in_sq;
            i += 1;
            continue;
        }
        if !in_str && !in_sq {
            if b == b'(' {
                let mut end = i;
                while end > 0 && bytes[end - 1].is_ascii_whitespace() {
                    end -= 1;
                }
                let mut start = end;
                while start > 0 && is_ident_byte(bytes[start - 1]) {
                    start -= 1;
                }
                let fname = if start < end {
                    Some(&bytes[start..end])
                } else {
                    None
                };
                open_stack.push(fname);
            } else if b == b')' {
                open_stack.pop();
            }
        }
        i += 1;
    }
    // Walk from innermost enclosing call outward: stop at the first enclosing function that is
    // neither bare grouping parens nor a proven elementwise array-preserving function.
    for entry in open_stack.iter().rev() {
        let Some(fn_name) = entry else {
            continue;
        };
        if fn_name.eq_ignore_ascii_case(b"SUMPRODUCT") {
            return true;
        }
        if ELEMENTWISE_ARRAY_SAFE
            .iter()
            .any(|safe| fn_name.eq_ignore_ascii_case(safe))
        {
            continue;
        }
        return false;
    }
    false
}

/// Strict, UTF-8-safe, string-literal-aware, single-pass-entity-safe F5 lowering (H2 + H7 + Item 2).
/// ONLY lowers when BOTH endpoints are PROVEN integer row bounds (1..=1_048_576):
/// either an integer literal (`1`, `"46023"`) or a plain same-sheet cell reference present in `proven_integer_cells`.
/// When `require_array_context` is true (legacy non-array cells with `calcChain`/`XLDAPR` evidence),
/// only lowers occurrences enclosed in an array-forcing call (`SUMPRODUCT(...)`) so legacy `@ROW`
/// implicit intersection is never bypassed.
fn lower_row_indirect_exact_span(
    raw_xml_f: &str,
    decoded_f: &str,
    proven_integer_cells: &HashSet<(u32, u32)>,
    require_array_context: bool,
) -> Option<(String, String)> {
    if !decoded_f.to_ascii_uppercase().contains("INDIRECT") {
        return None;
    }

    let mut raw_out = String::with_capacity(raw_xml_f.len() + 32);
    let mut changed = false;
    let bytes = raw_xml_f.as_bytes();
    let n = bytes.len();
    let mut i = 0usize;
    let mut last_copied = 0usize;
    let mut in_str = false;
    let mut in_sq = false;

    while i < n {
        if !in_sq {
            if let Some(q_len) = xml_quote_entity_len(&bytes[i..]) {
                in_str = !in_str;
                i += q_len;
                continue;
            }
        }
        let b = bytes[i];
        if !in_sq && b == b'"' {
            if in_str && i + 1 < n && bytes[i + 1] == b'"' {
                i += 2;
                continue;
            }
            in_str = !in_str;
            i += 1;
            continue;
        }
        if !in_str && b == b'\'' {
            if in_sq && i + 1 < n && bytes[i + 1] == b'\'' {
                i += 2;
                continue;
            }
            in_sq = !in_sq;
            i += 1;
            continue;
        }
        if in_str || in_sq {
            i += 1;
            continue;
        }

        let prev_ok = i == 0 || !is_ident_byte(bytes[i - 1]);
        if prev_ok && i + 4 <= n && bytes[i..i + 3].eq_ignore_ascii_case(b"ROW") {
            let mut j = i + 3;
            while j < n && bytes[j].is_ascii_whitespace() {
                j += 1;
            }
            if j < n && bytes[j] == b'(' {
                if (!require_array_context || is_inside_array_forcing_call(raw_xml_f, i))
                    && let Some(row_close) = find_matching_paren_xml(raw_xml_f, j)
                {
                    let row_inner_raw = &raw_xml_f[j + 1..row_close];
                    let row_inner_dec = unescape_xml_once(row_inner_raw);
                    if let Some(seq_dec) =
                        try_lower_single_row_indirect(&row_inner_dec, proven_integer_cells)
                    {
                        raw_out.push_str(&raw_xml_f[last_copied..i]);
                        raw_out.push_str(&escape_xml_text(&seq_dec));
                        last_copied = row_close + 1;
                        i = row_close + 1;
                        changed = true;
                        continue;
                    }
                }
            }
        }
        i += 1;
    }

    if !changed {
        return None;
    }
    raw_out.push_str(&raw_xml_f[last_copied..]);
    let new_decoded = unescape_xml_once(&raw_out);
    let with_eq = if new_decoded.trim_start().starts_with('=') {
        new_decoded.clone()
    } else {
        format!("={new_decoded}")
    };
    if formualizer_parse::parser::parse(&with_eq).is_err() {
        return None;
    }
    Some((raw_out, new_decoded))
}

fn xml_quote_entity_len(slice: &[u8]) -> Option<usize> {
    if slice.starts_with(b"&quot;") {
        Some(6)
    } else if slice.starts_with(b"&#34;") {
        Some(5)
    } else if slice.len() >= 6 && slice[..6].eq_ignore_ascii_case(b"&#x22;") {
        Some(6)
    } else {
        None
    }
}

fn strip_outer_parens(mut expr: &str) -> &str {
    loop {
        let t = expr.trim();
        if t.len() >= 2 && t.starts_with('(') && t.ends_with(')') {
            if find_matching_paren_plain(t, 0) == Some(t.len() - 1) {
                expr = &t[1..t.len() - 1];
                continue;
            }
        }
        return t;
    }
}

fn parse_plain_digits_row_int(s: &str) -> Option<i64> {
    if !s.is_empty() && s.bytes().all(|b| b.is_ascii_digit()) {
        let n = s.parse::<i64>().ok()?;
        if (1..=1_048_576).contains(&n) {
            return Some(n);
        }
    }
    None
}

fn parse_strict_row_integer(expr: &str) -> Option<i64> {
    let t = strip_outer_parens(expr);
    let inner = if t.len() >= 2 && t.starts_with('"') && t.ends_with('"') {
        &t[1..t.len() - 1]
    } else {
        t
    };
    parse_plain_digits_row_int(inner)
}

fn is_proven_integer_endpoint(expr: &str, proven_integer_cells: &HashSet<(u32, u32)>) -> bool {
    let u = strip_outer_parens(expr);
    if parse_strict_row_integer(u).is_some() {
        return true;
    }
    // Plain same-sheet A1 cell reference (with optional `$` anchors, NO `!`, NO operators, NO functions)
    if !u.contains('!')
        && !u.contains(':')
        && u.bytes()
            .all(|b| b.is_ascii_alphanumeric() || b == b'$')
    {
        let bare = u.replace('$', "");
        if let Some((r, c)) = parse_a1(&bare) {
            return proven_integer_cells.contains(&(r, c));
        }
    }
    false
}

fn try_lower_single_row_indirect(
    row_inner_dec: &str,
    proven_integer_cells: &HashSet<(u32, u32)>,
) -> Option<String> {
    let trimmed = row_inner_dec.trim();
    if trimmed.len() < 12 || !trimmed.as_bytes()[..8].eq_ignore_ascii_case(b"INDIRECT") {
        return None;
    }
    let rest = trimmed[8..].trim_start();
    if !rest.starts_with('(') {
        return None;
    }
    let close = find_matching_paren_plain(rest, 0)?;
    if !rest[close + 1..].trim().is_empty() {
        return None;
    }
    let ind_inner = rest[1..close].trim();

    // Must have STRICTLY ONE argument (never `INDIRECT(1&":"&3, TRUE)` -> fixes H2!)
    if has_top_level_comma(ind_inner) {
        return None;
    }

    // Static quoted integer row range like `"1:5"` — require raw ASCII digits on each side (NEVER `"(1):(2)"`!)
    if ind_inner.len() >= 5 && ind_inner.starts_with('"') && ind_inner.ends_with('"') {
        let inner = &ind_inner[1..ind_inner.len() - 1];
        if !inner.contains('"') {
            if let Some((a, b)) = inner.split_once(':') {
                if let (Some(n1), Some(n2)) =
                    (parse_plain_digits_row_int(a), parse_plain_digits_row_int(b))
                {
                    let lo = n1.min(n2);
                    let count = (n1 - n2).abs() + 1;
                    return Some(format!("SEQUENCE({count},1,{lo},1)"));
                }
            }
        }
    }

    let (lhs, rhs) = split_numeric_colon_concat(ind_inner)?;
    if !is_proven_integer_endpoint(&lhs, proven_integer_cells)
        || !is_proven_integer_endpoint(&rhs, proven_integer_cells)
    {
        return None;
    }

    Some(format!(
        "SEQUENCE(ABS(({rhs})-({lhs}))+1,1,MIN(({lhs}),({rhs})),1)"
    ))
}

fn has_top_level_comma(s: &str) -> bool {
    let bytes = s.as_bytes();
    let mut depth = 0usize;
    let mut in_str = false;
    let mut in_sq = false;
    let mut i = 0;
    while i < bytes.len() {
        let b = bytes[i];
        if in_str {
            if b == b'"' {
                if i + 1 < bytes.len() && bytes[i + 1] == b'"' {
                    i += 2;
                    continue;
                }
                in_str = false;
            }
            i += 1;
            continue;
        }
        if in_sq {
            if b == b'\'' {
                if i + 1 < bytes.len() && bytes[i + 1] == b'\'' {
                    i += 2;
                    continue;
                }
                in_sq = false;
            }
            i += 1;
            continue;
        }
        match b {
            b'"' => in_str = true,
            b'\'' => in_sq = true,
            b'(' | b'[' | b'{' => depth += 1,
            b')' | b']' | b'}' => depth = depth.saturating_sub(1),
            b',' if depth == 0 => return true,
            _ => {}
        }
        i += 1;
    }
    false
}

fn split_numeric_colon_concat(expr: &str) -> Option<(String, String)> {
    let mut parts: Vec<&str> = Vec::new();
    let bytes = expr.as_bytes();
    let mut depth = 0usize;
    let mut in_str = false;
    let mut in_sq = false;
    let mut start = 0usize;
    let mut i = 0usize;

    while i < bytes.len() {
        let b = bytes[i];
        if in_str {
            if b == b'"' {
                if i + 1 < bytes.len() && bytes[i + 1] == b'"' {
                    i += 2;
                    continue;
                }
                in_str = false;
            }
            i += 1;
            continue;
        }
        if in_sq {
            if b == b'\'' {
                if i + 1 < bytes.len() && bytes[i + 1] == b'\'' {
                    i += 2;
                    continue;
                }
                in_sq = false;
            }
            i += 1;
            continue;
        }
        match b {
            b'"' => in_str = true,
            b'\'' => in_sq = true,
            b'(' | b'[' | b'{' => depth += 1,
            b')' | b']' | b'}' => depth = depth.saturating_sub(1),
            b'&' if depth == 0 => {
                parts.push(expr[start..i].trim());
                start = i + 1;
            }
            _ => {}
        }
        i += 1;
    }
    parts.push(expr[start..].trim());

    if parts.len() == 3 && parts[1] == "\":\"" && !parts[0].is_empty() && !parts[2].is_empty() {
        return Some((parts[0].to_string(), parts[2].to_string()));
    }
    None
}

fn find_matching_paren_xml(s: &str, open_idx: usize) -> Option<usize> {
    let bytes = s.as_bytes();
    let mut depth = 0usize;
    let mut in_str = false;
    let mut in_sq = false;
    let mut i = open_idx;
    while i < bytes.len() {
        if !in_sq {
            if let Some(q_len) = xml_quote_entity_len(&bytes[i..]) {
                in_str = !in_str;
                i += q_len;
                continue;
            }
        }
        let b = bytes[i];
        if !in_sq && b == b'"' {
            if in_str && i + 1 < bytes.len() && bytes[i + 1] == b'"' {
                i += 2;
                continue;
            }
            in_str = !in_str;
            i += 1;
            continue;
        }
        if !in_str && b == b'\'' {
            if in_sq && i + 1 < bytes.len() && bytes[i + 1] == b'\'' {
                i += 2;
                continue;
            }
            in_sq = !in_sq;
            i += 1;
            continue;
        }
        if !in_str && !in_sq {
            if b == b'(' {
                depth += 1;
            } else if b == b')' {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    return Some(i);
                }
            }
        }
        i += 1;
    }
    None
}

fn find_matching_paren_plain(s: &str, open_idx: usize) -> Option<usize> {
    let bytes = s.as_bytes();
    let mut depth = 0usize;
    let mut in_str = false;
    let mut in_sq = false;
    let mut i = open_idx;
    while i < bytes.len() {
        let b = bytes[i];
        if in_str {
            if b == b'"' {
                if i + 1 < bytes.len() && bytes[i + 1] == b'"' {
                    i += 2;
                    continue;
                }
                in_str = false;
            }
            i += 1;
            continue;
        }
        if in_sq {
            if b == b'\'' {
                if i + 1 < bytes.len() && bytes[i + 1] == b'\'' {
                    i += 2;
                    continue;
                }
                in_sq = false;
            }
            i += 1;
            continue;
        }
        match b {
            b'"' => in_str = true,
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
        i += 1;
    }
    None
}

fn is_ident_byte(b: u8) -> bool {
    b.is_ascii_alphanumeric() || b == b'_' || b == b'.'
}

/// Single-pass XML unescape via `quick-xml` (NEVER double-decodes `&amp;lt;` — fixes H7!).
fn unescape_xml_once(s: &str) -> String {
    quick_xml::escape::unescape(s)
        .map(|cow| cow.into_owned())
        .unwrap_or_else(|_| s.to_string())
}

fn escape_xml_text(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for ch in s.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            _ => out.push(ch),
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_row_indirect_rewrite_strict() {
        let mut proven = HashSet::new();
        proven.insert((3, 10)); // J3
        proven.insert((4, 10)); // J4
        let f = r#"SUMPRODUCT(--(WEEKDAY(ROW(INDIRECT(J$3&amp;&quot;:&quot;&amp;J$4)))=2))*$D$178*J20"#;
        let dec = unescape_xml_once(f);
        let (raw, new_dec) = lower_row_indirect_exact_span(f, &dec, &proven, true).unwrap();
        assert_eq!(
            new_dec,
            "SUMPRODUCT(--(WEEKDAY(SEQUENCE(ABS((J$4)-(J$3))+1,1,MIN((J$3),(J$4)),1))=2))*$D$178*J20"
        );
        assert!(raw.contains("SEQUENCE("));

        let empty = HashSet::new();
        // Blocker 4: UTF-8 multibyte chars must NEVER panic in scanner or lowering!
        assert!(!formula_uses_row_or_column(r#"LEN("é")"#));
        let u = r#"LEN(&quot;é&quot;)+SUM(ROW(INDIRECT(&quot;1:3&quot;)))"#;
        assert!(lower_row_indirect_exact_span(u, &unescape_xml_once(u), &empty, false).is_some());
        // Legacy non-array cell with calcChain/XLDAPR must NOT bypass `@ROW` inside SUM(...),
        // nor inside functions that override SUMPRODUCT array context (TRANSPOSE, VLOOKUP, N)!
        assert!(lower_row_indirect_exact_span(u, &unescape_xml_once(u), &empty, true).is_none());
        for nested_override in [
            r#"SUMPRODUCT(TRANSPOSE(ROW(INDIRECT(&quot;1:2&quot;))))"#,
            r#"SUMPRODUCT(VLOOKUP(ROW(INDIRECT(&quot;1:2&quot;)),A1:B1,2,FALSE))"#,
            r#"SUMPRODUCT(N(ROW(INDIRECT(&quot;1:2&quot;))))"#,
            r#"SUMPRODUCT(SUM(ROW(INDIRECT(&quot;1:2&quot;))))"#,
        ] {
            assert!(
                lower_row_indirect_exact_span(
                    nested_override,
                    &unescape_xml_once(nested_override),
                    &empty,
                    true
                )
                .is_none(),
                "must NOT lower when intervening function overrides SUMPRODUCT array context: {nested_override}"
            );
        }

        // H2 + Item 2: Must NOT lower unproven endpoints (A1 strings, cross-sheet GS!A1, LEFT(...), 3/2, 2-arg)!
        for bad_expr in [
            r#"SUM(ROW(INDIRECT(&quot;A1&quot;&amp;&quot;:&quot;&amp;&quot;A2&quot;)))"#,
            r#"SUM(ROW(INDIRECT((&quot;A1&quot;)&amp;&quot;:&quot;&amp;(&quot;A2&quot;))))"#,
            r#"SUM(ROW(INDIRECT(1.5&amp;&quot;:&quot;&amp;3.5)))"#,
            r#"SUM(ROW(INDIRECT(1&amp;&quot;:&quot;&amp;3,TRUE)))"#,
            r#"SUM(ROW(INDIRECT(GS!A1&amp;&quot;:&quot;&amp;GS!B1)))"#,
            r#"SUM(ROW(INDIRECT(LEFT(&quot;A1&quot;,2)&amp;&quot;:&quot;&amp;LEFT(&quot;A2&quot;,2))))"#,
            r#"SUM(ROW(INDIRECT(3/2&amp;&quot;:&quot;&amp;7/2)))"#,
        ] {
            assert!(
                lower_row_indirect_exact_span(bad_expr, &unescape_xml_once(bad_expr), &proven, false)
                    .is_none(),
                "must NOT lower uncertain endpoint: {bad_expr}"
            );
        }

        // H7: Must NOT double-decode literal "&lt;" in unrelated part of formula!
        let lit_ent = r#"SUM(ROW(INDIRECT(1&amp;&quot;:&quot;&amp;2)))+LEN(&quot;&amp;lt;&quot;)"#;
        let (raw2, dec2) =
            lower_row_indirect_exact_span(lit_ent, &unescape_xml_once(lit_ent), &empty, false)
                .unwrap();
        assert!(
            raw2.contains("&amp;lt;"),
            "literal &lt; must stay escaped as &amp;lt;: {raw2}"
        );
        assert!(
            dec2.contains(r#"LEN("&lt;")"#),
            "decoded must keep literal &lt;: {dec2}"
        );
    }

    #[test]
    fn test_balance_and_real_parser_f4() {
        let f = "IF(A1,\"café\",IF(A2,\"b\",IF(A3,\"c\",\"d\"))";
        let err = validate_formula_strict(f).unwrap_err();
        assert_eq!(err.char_offset, f.chars().count());
        assert!(
            err.suggestion
                .unwrap()
                .contains("Append 1 closing parenthesis")
        );

        // H6: Balanced invalid formulas must ALSO be caught by real parser!
        assert!(validate_formula_strict("1+").is_err());
        assert!(validate_formula_strict("1+*2").is_err());
    }
}
