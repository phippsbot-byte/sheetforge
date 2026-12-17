use std::collections::{BTreeMap, BTreeSet, HashSet};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, AtomicU64, AtomicUsize, Ordering};
use std::time::Instant;

use anyhow::{Context, Result, bail};
use calamine::{Data, Reader, open_workbook_auto};
use formualizer::{
    LiteralValue, Workbook, XlsxCellContent, XlsxCellEdit, XlsxRecalculateOptions,
};
use serde::{Deserialize, Serialize};

use crate::address::{format_a1, parse_cell_ref, parse_range_ref};
use crate::format::StyleRegistry;
use crate::ooxml_sanitize::{
    AutoHealNote, PreflightDefect, PreflightResult, preflight_and_normalize_xlsx,
    restore_original_formulas_lossless,
};
use crate::render::{
    CellHighlight, RenderCell, RenderGrid, RenderPrefs, render_grid_to_png_bytes,
    write_render_output,
};
use crate::style_writer::{SheetStyleSpec, apply_create_styles};
use crate::xml_patch::{
    FormulaCacheValue, PackageInventory, PreservationReceipt, RawXmlEdit, RawXmlValue,
    backfill_formula_caches_lossless, compare_zip_parts, inject_raw_edits_lossless,
    inspect_zip_package, parse_all_sheets_xml_meta, sha256_hex,
};

/// Default formula limit for trusted local workbooks (2,000,000 formulas; formualizer's raw default is 100k).
pub const DEFAULT_MAX_FORMULAS: usize = 2_000_000;
/// Default affected-dependency work-unit limit (2,000,000,000; formualizer's raw default is 10M).
pub const DEFAULT_MAX_WORK: u64 = 2_000_000_000;
/// Absolute floor below which relative error is noise (e.g. near-zero residuals like 1e-12 vs 0).
pub const REL_DIFF_ABS_FLOOR: f64 = 1e-6;

static MAX_FORMULAS_LIMIT: AtomicUsize = AtomicUsize::new(DEFAULT_MAX_FORMULAS);
static MAX_WORK_LIMIT: AtomicU64 = AtomicU64::new(DEFAULT_MAX_WORK);
static MAX_WORK_EXPLICIT: AtomicBool = AtomicBool::new(false);
static LENIENT_MODE: AtomicBool = AtomicBool::new(false);

pub fn set_max_formulas_limit(limit: usize) {
    MAX_FORMULAS_LIMIT.store(limit.max(1_000), Ordering::Relaxed);
}

pub fn set_max_work_limit(limit: u64) {
    MAX_WORK_LIMIT.store(limit.max(1), Ordering::Relaxed);
    MAX_WORK_EXPLICIT.store(true, Ordering::Relaxed);
}

pub fn set_lenient_mode(enabled: bool) {
    LENIENT_MODE.store(enabled, Ordering::Relaxed);
}

/// Snapshot of process-wide engine options so MCP calls can cleanly scope & restore them (H10).
#[derive(Debug, Clone, Copy)]
pub struct EngineRuntimeSnapshot {
    pub max_formulas: usize,
    pub max_work: u64,
    pub max_work_explicit: bool,
    pub lenient: bool,
}

pub fn snapshot_engine_options() -> EngineRuntimeSnapshot {
    EngineRuntimeSnapshot {
        max_formulas: MAX_FORMULAS_LIMIT.load(Ordering::Relaxed),
        max_work: MAX_WORK_LIMIT.load(Ordering::Relaxed),
        max_work_explicit: MAX_WORK_EXPLICIT.load(Ordering::Relaxed),
        lenient: LENIENT_MODE.load(Ordering::Relaxed),
    }
}

pub fn restore_engine_options(snap: EngineRuntimeSnapshot) {
    MAX_FORMULAS_LIMIT.store(snap.max_formulas, Ordering::Relaxed);
    MAX_WORK_LIMIT.store(snap.max_work, Ordering::Relaxed);
    MAX_WORK_EXPLICIT.store(snap.max_work_explicit, Ordering::Relaxed);
    LENIENT_MODE.store(snap.lenient, Ordering::Relaxed);
}

pub fn is_lenient_mode() -> bool {
    if LENIENT_MODE.load(Ordering::Relaxed) {
        return true;
    }
    std::env::var("SHEETFORGE_LENIENT")
        .map(|v| matches!(v.trim().to_ascii_lowercase().as_str(), "1" | "true" | "yes"))
        .unwrap_or(false)
}

pub fn current_max_formulas_limit() -> usize {
    let configured = MAX_FORMULAS_LIMIT.load(Ordering::Relaxed);
    if configured == DEFAULT_MAX_FORMULAS
        && let Ok(env_val) = std::env::var("SHEETFORGE_MAX_FORMULAS")
        && let Ok(parsed) = env_val.trim().parse::<usize>()
        && parsed >= 1_000
    {
        return parsed;
    }
    configured
}

/// Effective `max_affected_work` actually passed to formualizer (H9).
/// When the user explicitly sets `--max-work` or `SHEETFORGE_MAX_WORK`, that exact value is honored
/// (even if lower than `max_formulas * 200`). Otherwise scales cleanly with `max_formulas`.
pub fn current_max_work_limit() -> u64 {
    if MAX_WORK_EXPLICIT.load(Ordering::Relaxed) {
        return MAX_WORK_LIMIT.load(Ordering::Relaxed);
    }
    if let Ok(env_val) = std::env::var("SHEETFORGE_MAX_WORK")
        && let Ok(parsed) = env_val.trim().parse::<u64>()
        && parsed >= 1
    {
        return parsed;
    }
    let max_f = current_max_formulas_limit();
    DEFAULT_MAX_WORK.max((max_f as u64).saturating_mul(200))
}

/// Build `XlsxRecalculateOptions` scaled for trusted local workbooks up to
/// `current_max_formulas_limit()` and `current_max_work_limit()`.
pub fn workbook_recalc_options() -> XlsxRecalculateOptions {
    let max_f = current_max_formulas_limit();
    let max_w = current_max_work_limit();
    let mut opts = XlsxRecalculateOptions::workbook();
    opts.limits.max_formula_cells = max_f;
    opts.limits.max_cells = max_f.saturating_mul(10).max(20_000_000);
    opts.limits.max_operation_roots = max_f;
    opts.limits.max_operation_text_bytes = 64 << 20;
    opts.limits.max_affected_regions = max_f;
    opts.limits.max_affected_work = max_w;
    opts.limits.max_input_bytes = 256 << 20;
    opts.limits.max_expanded_bytes = 1024 << 20;
    opts.limits.max_worksheet_bytes = 512 << 20;
    opts.limits.max_output_bytes = 256 << 20;
    opts.limits.max_text_bytes = 512 << 20;
    opts.limits.max_affected_scratch_bytes = 256 << 20;
    opts
}

/// Run OOXML preflight/normalization, enforce strict vs lenient blocking defects, open the workbook
/// in source-preserving mode, and install runtime extensions ONLY if needed (H4) with 100%
/// identical calculation semantics between read-only and preserving paths (C4).
fn open_preserving_with_preflight(
    bytes: &[u8],
    context: &str,
    lenient: bool,
    detach_for_read_only: bool,
) -> Result<(Workbook, PreflightResult, f64)> {
    let preflight = preflight_and_normalize_xlsx(bytes, lenient)?;
    if !lenient && preflight.has_blocking_defects() {
        bail!("{context}:\n{}", preflight.format_blocking_error());
    }
    let t_open = Instant::now();
    let mut wb =
        Workbook::open_preserving(preflight.normalized_bytes.clone(), workbook_recalc_options())
            .map_err(|e| explain_recalc_err(context, e))?;
    let graph_build_ms = t_open.elapsed().as_secs_f64() * 1000.0;
    if detach_for_read_only {
        wb.detach_preserving();
    }
    // Built-in Formualizer ROW/COLUMN now natively return Excel-standard arrays (no
    // ExternalOverride / UnverifiedProvider needed).
    let _ = preflight.needs_array_row_col_ext;
    Ok((wb, preflight, graph_build_ms))
}

/// Open an `.xlsx`/`.xlsm` in detached in-memory mode for read-only workloads (`whatif`, `scenarios`,
/// `goalseek`) using the active lenient setting and identical calculation semantics.
fn open_preserving_extended(bytes: Vec<u8>, context: &str) -> Result<Workbook> {
    let (wb, _, _) = open_preserving_with_preflight(&bytes, context, is_lenient_mode(), true)?;
    Ok(wb)
}

/// Convert an evaluated Workbook into preserved `.xlsx` bytes, backfilling any formula `<v>`
/// caches left blank solely because Sheetforge's verified `ROW()` / `COLUMN()` array extensions
/// were invoked, and restoring untouched original `<f>` formulas for lowered `ROW(INDIRECT)` and
/// lenient-excluded cells (NEVER overwriting explicitly edited coordinates — fixes C1!).
fn materialize_preserved_extended(
    wb: &Workbook,
    preflight: Option<&PreflightResult>,
    edited_coords: &HashSet<(String, u32, u32)>,
    context: &str,
) -> Result<formualizer::XlsxRecalculateResult> {
    let mut res = wb
        .to_preserved_xlsx_bytes()
        .map_err(|e| explain_recalc_err(context, e))?;

    if res.coverage != formualizer_workbook::SourceCalculationCoverage::Complete {
        let parsed = parse_all_sheets_xml_meta(&res.bytes)
            .context("failed to inspect preserved workbook metadata for cache backfill")?;
        let mut caches: BTreeMap<(String, u32, u32), FormulaCacheValue> = BTreeMap::new();
        for (sheet, info) in &parsed {
            for (&(r, c), meta) in &info.cells {
                if meta.cached_value.as_deref().is_some_and(|s| !s.is_empty()) {
                    continue;
                }
                if wb.get_formula(sheet, r, c).is_none() {
                    continue;
                }
                if let Some(v) = wb.get_value(sheet, r, c) {
                    let cv = match v {
                        LiteralValue::Number(n) if n.is_finite() => FormulaCacheValue::Number(n),
                        LiteralValue::Int(i) => FormulaCacheValue::Number(i as f64),
                        LiteralValue::Boolean(b) => FormulaCacheValue::Bool(b),
                        LiteralValue::Text(s) => FormulaCacheValue::Text(s),
                        LiteralValue::Error(e) => FormulaCacheValue::Error(e.to_string()),
                        _ => continue,
                    };
                    caches.insert((sheet.clone(), r, c), cv);
                }
            }
        }
        if !caches.is_empty() {
            let (patched_bytes, injected) = backfill_formula_caches_lossless(&res.bytes, &caches)?;
            res.bytes = patched_bytes;
            res.cache_cells_changed = res.cache_cells_changed.max(injected);
        }
    }

    if let Some(pf) = preflight {
        res.bytes = restore_original_formulas_lossless(&res.bytes, pf, edited_coords)?;
    }

    Ok(res)
}

/// Recalculate raw `.xlsx`/`.xlsm` bytes with preflight normalization and runtime extensions.
fn recalculate_xlsx_bytes_extended(
    bytes: &[u8],
    context: &str,
) -> Result<(formualizer::XlsxRecalculateResult, PreflightResult, RecalcTimings)> {
    let (mut wb, preflight, graph_build_ms) =
        open_preserving_with_preflight(bytes, context, is_lenient_mode(), false)?;
    let t_eval = Instant::now();
    wb.evaluate_all()
        .map_err(|e| explain_recalc_err(context, e))?;
    let first_eval_ms = t_eval.elapsed().as_secs_f64() * 1000.0;
    let t_ser = Instant::now();
    let empty_edits = HashSet::new();
    let res = materialize_preserved_extended(&wb, Some(&preflight), &empty_edits, context)?;
    let serialize_ms = t_ser.elapsed().as_secs_f64() * 1000.0;
    let timings = RecalcTimings {
        preflight_ms: preflight.elapsed_ms,
        graph_build_ms,
        first_eval_ms,
        serialize_ms,
    };
    Ok((res, preflight, timings))
}

pub fn explain_recalc_err(context: &str, err: impl std::fmt::Display) -> anyhow::Error {
    let msg = err.to_string();
    let lower = msg.to_ascii_lowercase();
    if lower.contains("work_units") {
        anyhow::anyhow!(
            "{context}: {msg} (effective `max_affected_work` = {}; raise with `--max-work <N>` or `SHEETFORGE_MAX_WORK=<N>`, or use `patch --no-recalc` for surgical OOXML edits)",
            current_max_work_limit()
        )
    } else if lower.contains("scratch_bytes") {
        anyhow::anyhow!(
            "{context}: {msg} (exceeded affected-dependency scratch memory budget `max_affected_scratch_bytes`; use `patch --no-recalc` for surgical OOXML edits)"
        )
    } else if lower.contains("output_items") || lower.contains("affected_regions") {
        anyhow::anyhow!(
            "{context}: {msg} (exceeded affected-region limit `max_affected_regions` = {}; raise with `--max-formulas <N>` or `SHEETFORGE_MAX_FORMULAS=<N>`)",
            current_max_formulas_limit()
        )
    } else if lower.contains("formula cell count") || lower.contains("operation_roots") {
        anyhow::anyhow!(
            "{context}: {msg} (exceeded `max_formula_cells` = {}; raise with `--max-formulas <N>` or `SHEETFORGE_MAX_FORMULAS=<N>`, or use `patch --no-recalc` for surgical OOXML edits)",
            current_max_formulas_limit()
        )
    } else if lower.contains("scratch") || (lower.contains("bytes") && lower.contains("limit")) {
        anyhow::anyhow!(
            "{context}: {msg} (exceeded OOXML memory/byte safety ceiling; use `patch --no-recalc` for surgical edits or split the workbook)"
        )
    } else if lower.contains("limit") {
        anyhow::anyhow!(
            "{context}: {msg} (configured limits: `--max-formulas {}`, `--max-work {}`)",
            current_max_formulas_limit(),
            current_max_work_limit()
        )
    } else {
        anyhow::anyhow!("{context}: {msg}")
    }
}

#[derive(Debug, Clone, Serialize)]
pub struct SheetSummary {
    pub name: String,
    pub rows: u32,
    pub cols: u32,
    pub non_empty_cells: usize,
    pub formula_cells: usize,
    pub error_cells: usize,
    pub header_preview: Vec<String>,
}

#[derive(Debug, Clone, Serialize)]
pub struct InspectReport {
    pub path: String,
    pub format: String,
    pub size_bytes: u64,
    pub sha256: String,
    pub elapsed_ms: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub stored_by: Option<String>,
    pub sheets: Vec<SheetSummary>,
    pub package: Option<PackageInventory>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub preflight_defects: Vec<PreflightDefect>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub auto_heals: Vec<AutoHealNote>,
}

#[derive(Debug, Clone, Serialize)]
pub struct CellDelta {
    pub sheet: String,
    pub cell: String,
    pub before: String,
    pub after: String,
    pub is_input: bool,
    pub formula: Option<String>,
}

#[derive(Debug, Clone, Serialize)]
pub struct PatchReport {
    pub input_path: String,
    pub output_path: Option<String>,
    pub dry_run: bool,
    pub recalculated: bool,
    pub elapsed_ms: f64,
    pub edits_applied: usize,
    pub formula_edits: usize,
    pub value_edits: usize,
    pub formula_cells_total: usize,
    pub cache_cells_changed: usize,
    pub deltas: Vec<CellDelta>,
    pub new_errors: Vec<String>,
    pub preservation: Option<PreservationReceipt>,
}

#[derive(Debug, Clone, Serialize)]
pub struct RecalcTimings {
    pub preflight_ms: f64,
    pub graph_build_ms: f64,
    pub first_eval_ms: f64,
    pub serialize_ms: f64,
}

#[derive(Debug, Clone, Serialize)]
pub struct RecalcReport {
    pub input_path: String,
    pub output_path: String,
    pub elapsed_ms: f64,
    pub timings: RecalcTimings,
    pub formula_cells: usize,
    pub cache_cells_changed: usize,
    pub worksheet_parts_changed: usize,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub auto_heals: Vec<AutoHealNote>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub lenient_defects_bypassed: Vec<PreflightDefect>,
    pub preservation: PreservationReceipt,
}

#[derive(Debug, Clone, Serialize)]
pub struct AuditIssue {
    pub severity: String,
    pub kind: String,
    pub sheet: String,
    pub cell: String,
    pub message: String,
}

#[derive(Debug, Clone, Serialize)]
pub struct AuditReport {
    pub path: String,
    pub elapsed_ms: f64,
    pub total_formulas: usize,
    pub error_count: usize,
    pub stale_cache_count: usize,
    pub hardcoded_override_count: usize,
    pub overflow_risk_count: usize,
    pub healthy: bool,
    pub issues: Vec<AuditIssue>,
}

#[derive(Debug, Clone, Serialize)]
pub struct DiffEntry {
    pub sheet: String,
    pub cell: String,
    pub value_a: String,
    pub value_b: String,
    pub formula_a: Option<String>,
    pub formula_b: Option<String>,
}

#[derive(Debug, Clone, Serialize)]
pub struct DiffReport {
    pub file_a: String,
    pub file_b: String,
    pub elapsed_ms: f64,
    pub total_differences: usize,
    pub differences: Vec<DiffEntry>,
}

#[derive(Debug, Clone, Serialize)]
pub struct ReadResult {
    pub path: String,
    pub sheet: String,
    pub range: String,
    pub rows: Vec<Vec<String>>,
    pub formulas: Option<Vec<Vec<Option<String>>>>,
}

#[derive(Debug, Clone, Serialize)]
pub struct RenderReport {
    pub input_path: String,
    pub output_path: String,
    pub format: String,
    pub range: String,
    pub formulas_shown: usize,
    pub errors_shown: usize,
    pub overflow_risks_shown: usize,
    pub elapsed_ms: f64,
}

#[derive(Debug, Clone, Serialize)]
pub struct ConvertReport {
    pub input_path: String,
    pub output_path: String,
    pub input_format: String,
    pub output_format: String,
    pub sheets_converted: usize,
    pub elapsed_ms: f64,
}

#[derive(Debug, Clone, Deserialize)]
pub struct CreateSheetSpec {
    pub name: String,
    #[serde(default)]
    pub rows: Vec<Vec<serde_json::Value>>,
    #[serde(default)]
    pub cells: BTreeMap<String, serde_json::Value>,
    #[serde(default)]
    pub style: Option<SheetStyleSpec>,
}

#[derive(Debug, Clone, Deserialize)]
pub struct CreateSpec {
    /// Optional workbook-level Excel theme: "navy" (default), "slate", "emerald", "crimson", "monochrome", "modern"/"aptos"
    #[serde(default)]
    pub theme: Option<String>,
    /// Optional workbook-level preferred font family (e.g. "Aptos", "Calibri", "Arial", "Helvetica Neue", "IBM Plex Sans")
    #[serde(default)]
    pub font_name: Option<String>,
    /// Optional workbook-level base body font size in points (default 11.0)
    #[serde(default)]
    pub font_size: Option<f64>,
    pub sheets: Vec<CreateSheetSpec>,
}

#[derive(Debug, Clone, Serialize)]
pub struct CreateReport {
    pub output_path: String,
    pub sheets_created: usize,
    pub formulas_calculated: usize,
    pub elapsed_ms: f64,
}

#[derive(Debug, Clone, Serialize)]
pub struct WhatIfReport {
    pub path: String,
    pub mode: String, // "1d" or "2d"
    pub input_a: String,
    pub input_b: Option<String>,
    pub outputs: Vec<String>,
    pub scenarios_evaluated: usize,
    pub elapsed_ms: f64,
    /// Table with header row + data rows ready for Markdown/JSON display
    pub table: Vec<Vec<String>>,
}

#[derive(Debug, Clone, Serialize)]
pub struct GoalSeekReport {
    pub path: String,
    pub vary_cell: String,
    pub target_cell: String,
    pub target_value: f64,
    pub initial_input: f64,
    pub solved_input: f64,
    pub achieved_output: f64,
    pub residual: f64,
    pub converged: bool,
    pub iterations: usize,
    pub elapsed_ms: f64,
    pub applied_output_path: Option<String>,
}

fn file_ext(path: &Path) -> String {
    path.extension()
        .and_then(|s| s.to_str())
        .unwrap_or("")
        .to_ascii_lowercase()
}

fn is_xlsx_family(path: &Path) -> bool {
    matches!(
        file_ext(path).as_str(),
        "xlsx" | "xlsm" | "xltx" | "xltm"
    )
}

pub fn format_literal(v: &LiteralValue) -> String {
    match v {
        LiteralValue::Empty => String::new(),
        LiteralValue::Pending => "<pending>".to_string(),
        LiteralValue::Int(i) => i.to_string(),
        LiteralValue::Number(n) => format_number(*n),
        LiteralValue::Text(s) => s.clone(),
        LiteralValue::Boolean(b) => if *b { "TRUE".into() } else { "FALSE".into() },
        LiteralValue::Date(d) => d.to_string(),
        LiteralValue::DateTime(dt) => dt.to_string(),
        LiteralValue::Time(t) => t.to_string(),
        LiteralValue::Duration(d) => format!("{d:?}"),
        LiteralValue::Error(e) => e.to_string(),
        LiteralValue::Array(arr) => format!("[{}x{}]", arr.len(), arr.first().map(|r| r.len()).unwrap_or(0)),
    }
}

fn format_number(n: f64) -> String {
    if !n.is_finite() {
        return "#NUM!".to_string();
    }
    if n.fract().abs() < 1e-10 && n.abs() < 1e15 {
        format!("{}", n.round() as i64)
    } else {
        let s = format!("{n:.6}");
        s.trim_end_matches('0').trim_end_matches('.').to_string()
    }
}

fn format_calamine_data(d: &Data) -> String {
    match d {
        Data::Empty => String::new(),
        Data::Int(i) => i.to_string(),
        Data::Float(f) => format_number(*f),
        Data::String(s) => s.clone(),
        Data::Bool(b) => if *b { "TRUE".into() } else { "FALSE".into() },
        Data::Error(e) => format!("{e}"),
        Data::DateTime(dt) => {
            let f = dt.as_f64();
            if (1.0..2_958_466.0).contains(&f) {
                crate::format::format_excel_date_serial(f, "yyyy-mm-dd")
            } else {
                format_number(f)
            }
        }
        Data::DateTimeIso(s) | Data::DurationIso(s) => s.clone(),
    }
}

/// Parse an edit value string into either a formula or a typed cell content.
#[derive(Debug, Clone)]
pub enum ParsedEditValue {
    Value(XlsxCellContent),
    Formula(String),
}

pub fn parse_edit_spec(spec: &str) -> Result<(Option<String>, u32, u32, ParsedEditValue)> {
    let (lhs, rhs) = spec
        .split_once('=')
        .ok_or_else(|| anyhow::anyhow!("invalid edit '{spec}': expected Sheet!A1=value"))?;
    let cref = parse_cell_ref(lhs)?;
    let val_str = rhs.trim();

    let parsed = if val_str.starts_with('=') {
        ParsedEditValue::Formula(val_str.to_string())
    } else if val_str.eq_ignore_ascii_case("clear") || val_str.is_empty() {
        ParsedEditValue::Value(XlsxCellContent::Clear)
    } else if val_str.eq_ignore_ascii_case("true") {
        ParsedEditValue::Value(XlsxCellContent::Boolean(true))
    } else if val_str.eq_ignore_ascii_case("false") {
        ParsedEditValue::Value(XlsxCellContent::Boolean(false))
    } else if let Ok(n) = val_str.parse::<f64>()
        && n.is_finite()
    {
        ParsedEditValue::Value(XlsxCellContent::Number(n))
    } else {
        // Strip surrounding quotes if explicitly quoted to force text
        let unquoted = if (val_str.starts_with('"') && val_str.ends_with('"') && val_str.len() >= 2)
            || (val_str.starts_with('\'') && val_str.ends_with('\'') && val_str.len() >= 2)
        {
            &val_str[1..val_str.len() - 1]
        } else {
            val_str
        };
        ParsedEditValue::Value(XlsxCellContent::Text(unquoted.to_string()))
    };

    Ok((cref.sheet, cref.row, cref.col, parsed))
}

fn validate_xlsx_path_safety(path: &Path) -> Result<()> {
    if is_xlsx_family(path) {
        let meta = std::fs::metadata(path)
            .with_context(|| format!("cannot stat '{}'", path.display()))?;
        if meta.len() as usize > crate::ooxml_sanitize::MAX_ARCHIVE_BYTES {
            bail!(
                "workbook size {} bytes exceeds maximum supported input size ({} bytes)",
                meta.len(),
                crate::ooxml_sanitize::MAX_ARCHIVE_BYTES
            );
        }
        let bytes = std::fs::read(path)
            .with_context(|| format!("cannot read file '{}'", path.display()))?;
        crate::ooxml_sanitize::validate_xlsx_zip_safety(&bytes)?;
    }
    Ok(())
}

pub fn inspect_file(path: &Path) -> Result<InspectReport> {
    let t0 = Instant::now();
    let raw_bytes = std::fs::read(path)
        .with_context(|| format!("cannot read file '{}'", path.display()))?;
    let size_bytes = raw_bytes.len() as u64;
    let sha256 = sha256_hex(&raw_bytes);
    let format = file_ext(path);
    if is_xlsx_family(path) {
        crate::ooxml_sanitize::validate_xlsx_zip_safety(&raw_bytes)?;
    }
    let mut wb = open_workbook_auto(path)
        .with_context(|| format!("failed to open workbook '{}'", path.display()))?;

    let (package, style_reg, xml_meta) = if is_xlsx_family(path) {
        (
            Some(inspect_zip_package(&raw_bytes)?),
            StyleRegistry::from_xlsx_bytes(&raw_bytes),
            parse_all_sheets_xml_meta(&raw_bytes)?,
        )
    } else {
        (None, StyleRegistry::default(), BTreeMap::new())
    };

    let sheet_names = wb.sheet_names().to_vec();
    let mut sheets = Vec::with_capacity(sheet_names.len());

    for name in &sheet_names {
        let mut non_empty = 0usize;
        let mut errors = 0usize;
        let mut rows = 0u32;
        let mut cols = 0u32;
        let mut header_preview = Vec::new();
        let sheet_xml = xml_meta.get(name);

        if let Ok(range) = wb.worksheet_range(name) {
            let (h, w) = range.get_size();
            let (sr, sc) = range.start().unwrap_or((0, 0));
            rows = sr + h as u32;
            cols = sc + w as u32;
            for (r_idx, row) in range.rows().enumerate() {
                for cell in row {
                    if !matches!(cell, Data::Empty) {
                        non_empty += 1;
                    }
                    if matches!(cell, Data::Error(_)) {
                        errors += 1;
                    }
                }
                if r_idx == 0 {
                    let abs_r = sr + 1;
                    for (c_idx, cell) in row.iter().take(12).enumerate() {
                        let abs_c = sc + c_idx as u32 + 1;
                        let style_idx = sheet_xml
                            .and_then(|sx| sx.cells.get(&(abs_r, abs_c)))
                            .and_then(|m| m.style_idx);
                        let s = match cell {
                            Data::Int(i) => style_reg.format_number_for_style(*i as f64, style_idx),
                            Data::Float(f) => style_reg.format_number_for_style(*f, style_idx),
                            Data::DateTime(dt) => style_reg.format_date_for_style(dt.as_f64(), style_idx),
                            _ => format_calamine_data(cell),
                        };
                        if !s.is_empty() {
                            header_preview.push(s);
                        }
                    }
                }
            }
        }

        let mut formula_cells = 0usize;
        if let Ok(frange) = wb.worksheet_formula(name) {
            for row in frange.rows() {
                for f in row {
                    if !f.is_empty() {
                        formula_cells += 1;
                    }
                }
            }
        }

        sheets.push(SheetSummary {
            name: name.clone(),
            rows,
            cols,
            non_empty_cells: non_empty,
            formula_cells,
            error_cells: errors,
            header_preview,
        });
    }

    let (stored_by, preflight_defects, auto_heals) = if is_xlsx_family(path) {
        let pf = preflight_and_normalize_xlsx(&raw_bytes, false)?;
        (pf.stored_by, pf.defects, pf.auto_heals)
    } else {
        (None, Vec::new(), Vec::new())
    };

    Ok(InspectReport {
        path: path.display().to_string(),
        format,
        size_bytes,
        sha256,
        elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
        stored_by,
        sheets,
        package,
        preflight_defects,
        auto_heals,
    })
}

pub fn read_range(
    path: &Path,
    range_spec: Option<&str>,
    include_formulas: bool,
) -> Result<ReadResult> {
    validate_xlsx_path_safety(path)?;
    let mut wb = open_workbook_auto(path)
        .with_context(|| format!("failed to open workbook '{}'", path.display()))?;
    let sheet_names = wb.sheet_names().to_vec();
    if sheet_names.is_empty() {
        bail!("workbook contains no sheets");
    }

    let parsed = match range_spec {
        Some(s) => parse_range_ref(s)?,
        None => crate::address::RangeRef {
            sheet: Some(sheet_names[0].clone()),
            start_row: 1,
            start_col: 1,
            end_row: 0,
            end_col: 0,
        },
    };

    let sheet_name = parsed
        .sheet
        .unwrap_or_else(|| sheet_names[0].clone());

    let range = wb
        .worksheet_range(&sheet_name)
        .with_context(|| format!("sheet '{sheet_name}' not found"))?;
    let formulas_grid = if include_formulas {
        wb.worksheet_formula(&sheet_name).ok()
    } else {
        None
    };

    let (sr, sc) = range.start().unwrap_or((0, 0));
    let (h, w) = range.get_size();
    let max_r = (sr + h as u32).max(1);
    let max_c = (sc + w as u32).max(1);

    let r1 = parsed.start_row.max(1);
    let c1 = parsed.start_col.max(1);
    let r2 = if parsed.end_row == 0 {
        max_r.min(r1 + 199)
    } else {
        parsed.end_row
    };
    let c2 = if parsed.end_col == 0 {
        max_c.min(c1 + 49)
    } else {
        parsed.end_col
    };

    let mut rows = Vec::with_capacity((r2 - r1 + 1) as usize);
    let mut formula_rows = if include_formulas {
        Some(Vec::with_capacity((r2 - r1 + 1) as usize))
    } else {
        None
    };

    for r in r1..=r2 {
        let mut row_vals = Vec::with_capacity((c2 - c1 + 1) as usize);
        let mut row_forms = if include_formulas {
            Some(Vec::with_capacity((c2 - c1 + 1) as usize))
        } else {
            None
        };
        for c in c1..=c2 {
            let val = range
                .get_value((r - 1, c - 1))
                .map(format_calamine_data)
                .unwrap_or_default();
            row_vals.push(val);

            if let Some(rf) = row_forms.as_mut() {
                let f = formulas_grid
                    .as_ref()
                    .and_then(|fg| fg.get_value((r - 1, c - 1)))
                    .filter(|s| !s.is_empty())
                    .map(|s| if s.starts_with('=') { s.clone() } else { format!("={s}") });
                rf.push(f);
            }
        }
        rows.push(row_vals);
        if let (Some(all_f), Some(rf)) = (formula_rows.as_mut(), row_forms) {
            all_f.push(rf);
        }
    }

    Ok(ReadResult {
        path: path.display().to_string(),
        sheet: sheet_name.clone(),
        range: format!(
            "{}!{}:{}",
            sheet_name,
            format_a1(r1, c1),
            format_a1(r2, c2)
        ),
        rows,
        formulas: formula_rows,
    })
}

fn normalize_cached_str(raw: &str) -> String {
    if let Ok(n) = raw.trim().parse::<f64>() {
        if n.fract() == 0.0 && n.abs() < 1e15 {
            format!("{:.0}", n)
        } else {
            format!("{n}")
        }
    } else {
        raw.to_string()
    }
}

fn snapshot_sparse_cells(
    wb: &Workbook,
    coords: &BTreeSet<(String, u32, u32)>,
    xml_fallback: Option<&BTreeMap<String, crate::xml_patch::SheetXmlInfo>>,
) -> BTreeMap<(String, u32, u32), (String, Option<String>, bool)> {
    let mut map = BTreeMap::new();
    for (sheet, r, c) in coords {
        let v = wb.get_value(sheet, *r, *c);
        let f = wb.get_formula(sheet, *r, *c);
        let mut is_err = matches!(v, Some(LiteralValue::Error(_)));
        let mut val_str = v.as_ref().map(format_literal).unwrap_or_default();
        if val_str.is_empty()
            && let Some(meta_map) = xml_fallback
            && let Some(sm) = meta_map.get(sheet)
            && let Some(cm) = sm.cells.get(&(*r, *c))
            && let Some(ref cached) = cm.cached_value
        {
            val_str = normalize_cached_str(cached);
            is_err = cm.cell_type.as_deref() == Some("e");
        }
        if !val_str.is_empty() || f.is_some() {
            map.insert((sheet.clone(), *r, *c), (val_str, f, is_err));
        }
    }
    map
}

pub fn load_edits_file(path: &Path) -> Result<Vec<String>> {
    let raw = std::fs::read_to_string(path)
        .with_context(|| format!("failed to read edits file '{}'", path.display()))?;
    let val: serde_json::Value = serde_json::from_str(&raw)
        .with_context(|| format!("invalid JSON in edits file '{}'", path.display()))?;
    match val {
        serde_json::Value::Array(arr) => {
            let mut out = Vec::with_capacity(arr.len());
            for item in arr {
                let s = item
                    .as_str()
                    .ok_or_else(|| anyhow::anyhow!("edits JSON array elements must be strings"))?;
                out.push(s.to_string());
            }
            Ok(out)
        }
        serde_json::Value::Object(map) => {
            let mut out = Vec::with_capacity(map.len());
            for (k, v) in map {
                let rhs = match v {
                    serde_json::Value::Null => "clear".to_string(),
                    serde_json::Value::Bool(b) => if b { "true" } else { "false" }.to_string(),
                    serde_json::Value::Number(n) => n.to_string(),
                    serde_json::Value::String(s) => s,
                    other => other.to_string(),
                };
                out.push(format!("{k}={rhs}"));
            }
            Ok(out)
        }
        _ => bail!("edits file must be a JSON array of 'Sheet!A1=val' strings or a JSON object map"),
    }
}

#[allow(dead_code)]
pub fn patch_file(
    path: &Path,
    edit_specs: &[String],
    output: Option<&Path>,
    in_place: bool,
    dry_run: bool,
) -> Result<PatchReport> {
    patch_file_with_options(path, edit_specs, output, in_place, dry_run, false)
}

pub fn patch_file_with_options(
    path: &Path,
    edit_specs: &[String],
    output: Option<&Path>,
    in_place: bool,
    dry_run: bool,
    no_recalc: bool,
) -> Result<PatchReport> {
    let t0 = Instant::now();
    if !is_xlsx_family(path) {
        bail!(
            "lossless patching requires .xlsx/.xlsm (got '.{}'). Use `sheetforge convert` first for legacy .xls/.xlsb.",
            file_ext(path)
        );
    }
    if edit_specs.is_empty() {
        bail!("no edits supplied (pass one or more --set Sheet!A1=value or --edits-file)");
    }

    let orig_bytes = std::fs::read(path)
        .with_context(|| format!("failed to read '{}'", path.display()))?;

    // Blocker 10: Enforce package-wide ZIP safety admission BEFORE any XML consumer reads the archive!
    crate::ooxml_sanitize::validate_xlsx_zip_safety(&orig_bytes)?;

    // Build sparse set of occupied coordinates directly from XML (avoids O(max_r * max_c) dense scans)
    let xml_meta = parse_all_sheets_xml_meta(&orig_bytes)?;

    if no_recalc {
        let inv = inspect_zip_package(&orig_bytes)?;
        // Use workbook tab order (NOT BTreeMap alphabetical order!) for default sheet resolution
        let sheet_names: Vec<String> = if !inv.sheet_order.is_empty() {
            inv.sheet_order.clone()
        } else {
            inv.sheet_xml_paths.keys().cloned().collect()
        };
        let default_sheet = sheet_names
            .first()
            .cloned()
            .ok_or_else(|| anyhow::anyhow!("workbook has no sheets"))?;

        let resolve_sheet = |opt: Option<String>| -> String {
            match opt {
                Some(s) => sheet_names
                    .iter()
                    .find(|cand| cand.eq_ignore_ascii_case(&s))
                    .cloned()
                    .unwrap_or(s),
                None => default_sheet.clone(),
            }
        };

        // Shared upfront formula validation + last-write-wins dedup (Item 1)
        let mut dedup_raw: Vec<(String, u32, u32, ParsedEditValue)> = Vec::new();
        let mut coord_idx: BTreeMap<(String, u32, u32), usize> = BTreeMap::new();
        for spec in edit_specs {
            let (sheet_opt, row, col, parsed) = parse_edit_spec(spec)?;
            let sheet = resolve_sheet(sheet_opt);
            if let ParsedEditValue::Formula(ref f) = parsed {
                let check_f = if f.trim_start().starts_with('=') {
                    f.clone()
                } else {
                    format!("={f}")
                };
                if let Err(err) = formualizer_parse::parser::parse(&check_f) {
                    bail!(
                        "invalid formula in edit '{spec}': {err} (refusing to write unparseable formula)"
                    );
                }
            }
            let key = (sheet.to_ascii_lowercase(), row, col);
            if let Some(&idx) = coord_idx.get(&key) {
                dedup_raw[idx] = (sheet, row, col, parsed);
            } else {
                coord_idx.insert(key, dedup_raw.len());
                dedup_raw.push((sheet, row, col, parsed));
            }
        }

        let mut raw_edits: Vec<RawXmlEdit> = Vec::with_capacity(dedup_raw.len());
        let mut value_count = 0usize;
        let mut formula_count = 0usize;
        let mut deltas = Vec::with_capacity(dedup_raw.len());

        for (sheet, row, col, parsed) in dedup_raw {
            let before = xml_meta
                .get(&sheet)
                .and_then(|sm| sm.cells.get(&(row, col)))
                .and_then(|cm| cm.cached_value.as_deref())
                .map(normalize_cached_str)
                .unwrap_or_default();

            let (raw_val, after_str, formula_opt) = match parsed {
                ParsedEditValue::Formula(f) => {
                    formula_count += 1;
                    let f_disp = if f.starts_with('=') { f.clone() } else { format!("={f}") };
                    (RawXmlValue::Formula(f), String::from("<pending Excel recalc>"), Some(f_disp))
                }
                ParsedEditValue::Value(content) => {
                    value_count += 1;
                    match content {
                        XlsxCellContent::Clear => (RawXmlValue::Clear, String::new(), None),
                        XlsxCellContent::Number(n) => {
                            (RawXmlValue::Number(n), format!("{n}"), None)
                        }
                        XlsxCellContent::Boolean(b) => (
                            RawXmlValue::Bool(b),
                            if b { "TRUE" } else { "FALSE" }.to_string(),
                            None,
                        ),
                        XlsxCellContent::Text(s) => (RawXmlValue::Text(s.clone()), s, None),
                        other => {
                            let s = format!("{other:?}");
                            (RawXmlValue::Text(s.clone()), s, None)
                        }
                    }
                }
            };

            raw_edits.push(RawXmlEdit {
                sheet: sheet.clone(),
                row,
                col,
                value: raw_val,
            });
            deltas.push(CellDelta {
                sheet,
                cell: format_a1(row, col),
                before,
                after: after_str,
                is_input: true,
                formula: formula_opt,
            });
        }

        let patched_bytes = inject_raw_edits_lossless(&orig_bytes, &raw_edits, true)?;
        let preservation = compare_zip_parts(&orig_bytes, &patched_bytes)?;

        let out_path_opt = if dry_run {
            None
        } else {
            let dest: PathBuf = if let Some(out) = output {
                out.to_path_buf()
            } else if in_place {
                path.to_path_buf()
            } else {
                let stem = path.file_stem().and_then(|s| s.to_str()).unwrap_or("workbook");
                let ext = file_ext(path);
                path.with_file_name(format!("{stem}.patched.{ext}"))
            };
            atomic_write_bytes(&dest, &patched_bytes)?;
            Some(dest.display().to_string())
        };

        return Ok(PatchReport {
            input_path: path.display().to_string(),
            output_path: out_path_opt,
            dry_run,
            recalculated: false,
            elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
            edits_applied: raw_edits.len(),
            formula_edits: formula_count,
            value_edits: value_count,
            formula_cells_total: 0,
            cache_cells_changed: 0,
            deltas,
            new_errors: Vec::new(),
            preservation: Some(preservation),
        });
    }

    let mut tracked_coords: BTreeSet<(String, u32, u32)> = BTreeSet::new();
    for (sheet_name, info) in &xml_meta {
        for &(r, c) in info.cells.keys() {
            tracked_coords.insert((sheet_name.clone(), r, c));
        }
    }

    // Open workbook ONCE in source-preserving mode (with preflight normalization)
    let (mut wb, preflight, _) = open_preserving_with_preflight(
        &orig_bytes,
        "failed to open workbook in source-preserving mode",
        is_lenient_mode(),
        false,
    )?;
    let sheet_names = wb.sheet_names();
    let default_sheet = sheet_names
        .first()
        .cloned()
        .ok_or_else(|| anyhow::anyhow!("workbook has no sheets"))?;

    // Blocker 1 + case-insensitive sheet resolution + deterministic last-write-wins dedup:
    // If the user submits conflicting edits for the same cell (e.g. `A1=10` then `A1==8+6`),
    // the LAST edit wins cleanly. Also validate every newly submitted formula up front so
    // malformed `--set 'A1==1+*2'` is rejected instead of silently turned into literal `#VALUE!`.
    let resolve_sheet_name = |opt: Option<String>| -> String {
        match opt {
            Some(s) => sheet_names
                .iter()
                .find(|cand| cand.eq_ignore_ascii_case(&s))
                .cloned()
                .unwrap_or(s),
            None => default_sheet.clone(),
        }
    };

    let mut dedup_edits: Vec<(String, u32, u32, ParsedEditValue)> = Vec::new();
    let mut coord_to_idx: BTreeMap<(String, u32, u32), usize> = BTreeMap::new();
    for spec in edit_specs {
        let (sheet_opt, row, col, parsed) = parse_edit_spec(spec)?;
        let sheet = resolve_sheet_name(sheet_opt);
        if let ParsedEditValue::Formula(ref f) = parsed {
            let check_f = if f.trim_start().starts_with('=') {
                f.clone()
            } else {
                format!("={f}")
            };
            if let Err(err) = formualizer_parse::parser::parse(&check_f) {
                bail!(
                    "invalid formula in edit '{spec}': {err} (refusing to write unparseable formula)"
                );
            }
        }
        let key = (sheet.to_ascii_lowercase(), row, col);
        if let Some(&idx) = coord_to_idx.get(&key) {
            dedup_edits[idx] = (sheet, row, col, parsed);
        } else {
            coord_to_idx.insert(key, dedup_edits.len());
            dedup_edits.push((sheet, row, col, parsed));
        }
    }

    let mut value_edits: Vec<XlsxCellEdit> = Vec::new();
    let mut formula_edits: Vec<(String, u32, u32, String)> = Vec::new();
    let mut input_coords: BTreeSet<(String, u32, u32)> = BTreeSet::new();
    let mut value_edited_coords: HashSet<(String, u32, u32)> = HashSet::new();

    for (sheet, row, col, parsed) in dedup_edits {
        input_coords.insert((sheet.clone(), row, col));
        tracked_coords.insert((sheet.clone(), row, col));
        match parsed {
            ParsedEditValue::Value(content) => {
                value_edited_coords.insert((sheet.clone(), row, col));
                value_edits.push(XlsxCellEdit {
                    sheet,
                    row,
                    col,
                    content,
                });
            }
            ParsedEditValue::Formula(f) => formula_edits.push((sheet, row, col, f)),
        }
    }

    // Snapshot baseline values BEFORE applying edits (using loaded cached values + XML fallback — avoids double full recalc!)
    let before_snap = snapshot_sparse_cells(&wb, &tracked_coords, Some(&xml_meta));
    let edited_coords_set: HashSet<(String, u32, u32)> = input_coords.iter().cloned().collect();

    // Item 2: Whenever ANY formula edit is present OR a value edit sets a non-integer while F5
    // formulas exist, apply ALL edits against UNLOWERED input BEFORE running preflight/F5 lowering
    // so F5 eligibility ALWAYS sees the exact post-edit values & formula cells!
    let any_non_int_value_edit = value_edits.iter().any(|ve| match &ve.content {
        XlsxCellContent::Number(n) => {
            !(n.is_finite() && n.fract() == 0.0 && *n >= 1.0 && *n <= 1_048_576.0)
        }
        _ => true,
    });
    let must_repreflight_post_edit =
        any_non_int_value_edit && !preflight.original_indirect_formulas.is_empty();

    let (after_snap, recalc_res) = if formula_edits.is_empty() && !must_repreflight_post_edit {
        // FAST PATH: single workbook instance, zero second ZIP parse or Arrow reload!
        wb.apply_preserving_edits(&value_edits)
            .map_err(|e| anyhow::anyhow!("failed to apply cell edits: {e}"))?;
        wb.evaluate_all()
            .map_err(|e| explain_recalc_err("recalculation failed", e))?;
        let res = materialize_preserved_extended(
            &wb,
            Some(&preflight),
            &edited_coords_set,
            "failed to serialize preserved XLSX",
        )?;
        let snap = snapshot_sparse_cells(&wb, &tracked_coords, None);
        (snap, res)
    } else {
        // UNIFIED POST-EDIT PREFLIGHT PATH (C1 + C2 + Blocker 1 + Item 2):
        // Apply ALL edits (value + formula) to pre-lowering XML so preflight/F5 sees the exact
        // post-edit cell types/values/formulas! Only use `preflight.normalized_bytes` as base if
        // an edit directly overwrites a broken shared-formula anchor that preflight already cleaned.
        drop(wb);
        let hits_broken_shared_anchor = !preflight.excluded_shared_followers_by_anchor.is_empty()
            && formula_edits.iter().any(|(_, r, c, _)| {
                let a1 = format_a1(*r, *c).to_ascii_uppercase();
                preflight
                    .excluded_shared_followers_by_anchor
                    .keys()
                    .any(|(_, anc)| anc.eq_ignore_ascii_case(&a1))
            });
        let base_bytes = if hits_broken_shared_anchor {
            // Restore original F5 expressions on top of broken-shared-cleaned XML so F5 still re-evaluates!
            restore_original_formulas_lossless(
                &preflight.normalized_bytes,
                &preflight,
                &edited_coords_set,
            )?
        } else {
            orig_bytes.clone()
        };
        let mut all_raw_edits: Vec<RawXmlEdit> =
            Vec::with_capacity(value_edits.len() + formula_edits.len());
        for ve in &value_edits {
            let raw_val = match &ve.content {
                XlsxCellContent::Clear => RawXmlValue::Clear,
                XlsxCellContent::Number(n) => RawXmlValue::Number(*n),
                XlsxCellContent::Boolean(b) => RawXmlValue::Bool(*b),
                XlsxCellContent::Text(s) => RawXmlValue::Text(s.clone()),
                other => RawXmlValue::Text(format!("{other:?}")),
            };
            all_raw_edits.push(RawXmlEdit {
                sheet: ve.sheet.clone(),
                row: ve.row,
                col: ve.col,
                value: raw_val,
            });
        }
        for (sheet, r, c, f) in &formula_edits {
            all_raw_edits.push(RawXmlEdit {
                sheet: sheet.clone(),
                row: *r,
                col: *c,
                value: RawXmlValue::Formula(f.clone()),
            });
        }
        let working_bytes = inject_raw_edits_lossless(&base_bytes, &all_raw_edits, false)?;
        let (mut after_wb, after_pf, _) = open_preserving_with_preflight(
            &working_bytes,
            "failed to open patched workbook for recalculation",
            is_lenient_mode(),
            false,
        )?;
        after_wb
            .evaluate_all()
            .map_err(|e| explain_recalc_err("recalculation failed", e))?;
        let mut res = materialize_preserved_extended(
            &after_wb,
            Some(&after_pf),
            &value_edited_coords,
            "failed to serialize preserved XLSX",
        )?;
        if hits_broken_shared_anchor {
            res.bytes =
                restore_original_formulas_lossless(&res.bytes, &preflight, &edited_coords_set)?;
        }
        let snap = snapshot_sparse_cells(&after_wb, &tracked_coords, None);
        (snap, res)
    };

    // Compute exact blast-radius diff across tracked sparse cells
    let mut deltas = Vec::new();
    let mut new_errors = Vec::new();

    for key in &tracked_coords {
        let (b_val, b_f, b_err) = before_snap
            .get(key)
            .cloned()
            .unwrap_or_else(|| (String::new(), None, false));
        let (a_val, a_f, a_err) = after_snap
            .get(key)
            .cloned()
            .unwrap_or_else(|| (String::new(), None, false));

        if b_val != a_val || b_f != a_f || b_err != a_err {
            let a1 = format_a1(key.1, key.2);
            if a_err && !b_err {
                new_errors.push(format!("{}!{}: {} (was '{}')", key.0, a1, a_val, b_val));
            }
            deltas.push(CellDelta {
                sheet: key.0.clone(),
                cell: a1,
                before: b_val,
                after: a_val,
                is_input: input_coords.contains(key),
                formula: a_f,
            });
        }
    }

    let preservation = compare_zip_parts(&orig_bytes, &recalc_res.bytes).ok();

    let out_path_opt: Option<PathBuf> = if dry_run {
        None
    } else if let Some(out) = output {
        Some(out.to_path_buf())
    } else if in_place {
        Some(path.to_path_buf())
    } else {
        // Default safe non-destructive output next to source file
        let stem = path.file_stem().and_then(|s| s.to_str()).unwrap_or("output");
        let ext = file_ext(path);
        let parent = path.parent().unwrap_or_else(|| Path::new("."));
        Some(parent.join(format!("{stem}.patched.{ext}")))
    };

    if let Some(ref dest) = out_path_opt {
        atomic_write_bytes(dest, &recalc_res.bytes)?;
    }

    Ok(PatchReport {
        input_path: path.display().to_string(),
        output_path: out_path_opt.map(|p| p.display().to_string()),
        dry_run,
        recalculated: true,
        elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
        edits_applied: value_edits.len() + formula_edits.len(),
        formula_edits: formula_edits.len(),
        value_edits: value_edits.len(),
        formula_cells_total: recalc_res.formula_cells,
        cache_cells_changed: recalc_res.cache_cells_changed,
        deltas,
        new_errors,
        preservation,
    })
}

pub fn recalc_file(path: &Path, output: Option<&Path>, in_place: bool) -> Result<RecalcReport> {
    let t0 = Instant::now();
    if !is_xlsx_family(path) {
        bail!("recalc requires .xlsx/.xlsm (got '.{}')", file_ext(path));
    }
    let orig_bytes = std::fs::read(path)
        .with_context(|| format!("failed to read '{}'", path.display()))?;
    let (res, preflight, timings) =
        recalculate_xlsx_bytes_extended(&orig_bytes, "recalculation failed")?;
    let preservation = compare_zip_parts(&orig_bytes, &res.bytes)?;

    let dest = if let Some(out) = output {
        out.to_path_buf()
    } else if in_place {
        path.to_path_buf()
    } else {
        let stem = path.file_stem().and_then(|s| s.to_str()).unwrap_or("output");
        let ext = file_ext(path);
        let parent = path.parent().unwrap_or_else(|| Path::new("."));
        parent.join(format!("{stem}.recalc.{ext}"))
    };

    atomic_write_bytes(&dest, &res.bytes)?;

    Ok(RecalcReport {
        input_path: path.display().to_string(),
        output_path: dest.display().to_string(),
        elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
        timings,
        formula_cells: res.formula_cells,
        cache_cells_changed: res.cache_cells_changed,
        worksheet_parts_changed: res.worksheet_parts_changed,
        auto_heals: preflight.auto_heals,
        lenient_defects_bypassed: preflight.defects,
        preservation,
    })
}

pub fn audit_file(path: &Path) -> Result<AuditReport> {
    let t0 = Instant::now();
    if !is_xlsx_family(path) {
        bail!("audit currently requires .xlsx/.xlsm (got '.{}')", file_ext(path));
    }

    let bytes = std::fs::read(path)
        .with_context(|| format!("failed to read '{}'", path.display()))?;

    // `audit` ALWAYS opens malformed workbooks in lenient mode so it can report every F3/F4
    // OOXML defect alongside formula errors, stale caches, overrides, and overflow risks.
    let (mut wb, preflight, _) =
        open_preserving_with_preflight(&bytes, "failed to open workbook for audit", true, true)?;
    let xml_sheets = parse_all_sheets_xml_meta(&preflight.normalized_bytes)?;
    wb.evaluate_all()
        .map_err(|e| explain_recalc_err("evaluation failed during audit", e))?;

    let mut issues = Vec::new();
    let mut total_formulas = 0usize;
    let mut error_count = 0usize;
    let mut stale_cache_count = 0usize;
    let mut hardcoded_override_count = 0usize;
    let mut overflow_risk_count = 0usize;

    // Surface all structural/syntax OOXML defects discovered in preflight
    for d in &preflight.defects {
        error_count += d.count;
        let mut msg = d.message.clone();
        if let Some(off) = d.char_offset {
            msg.push_str(&format!(" [char offset {off}]"));
        }
        if let Some(ref f) = d.formula {
            let preview = if f.chars().count() > 100 {
                let s: String = f.chars().take(97).collect();
                format!("{s}...")
            } else {
                f.clone()
            };
            msg.push_str(&format!(" | formula: \"{preview}\""));
        }
        if let Some(ref sug) = d.suggestion {
            msg.push_str(&format!(" | fix: {sug}"));
        }
        issues.push(AuditIssue {
            severity: "error".into(),
            kind: d.kind.clone(),
            sheet: d.sheet.clone(),
            cell: d.location.clone(),
            message: msg,
        });
    }

    for sheet in wb.sheet_names() {
        let Some(xml_info) = xml_sheets.get(&sheet) else {
            continue;
        };
        let mut formula_rows_by_col: BTreeMap<u32, Vec<u32>> = BTreeMap::new();
        let mut numeric_rows_by_col: BTreeMap<u32, Vec<(u32, String)>> = BTreeMap::new();

        for (&(r, c), meta) in &xml_info.cells {
            let val = wb.get_value(&sheet, r, c);
            let val_str = val.as_ref().map(format_literal).unwrap_or_default();
            let formula = wb.get_formula(&sheet, r, c);
            let a1 = format_a1(r, c);

            // 1. Excel error scan (check typed LiteralValue::Error, never misclassifying text `"#N/A"`!)
            if matches!(val, Some(LiteralValue::Error(_))) {
                error_count += 1;
                issues.push(AuditIssue {
                    severity: "error".into(),
                    kind: "formula_error".into(),
                    sheet: sheet.clone(),
                    cell: a1.clone(),
                    message: match &formula {
                        Some(f) => format!("evaluates to {val_str} (formula: {f})"),
                        None => format!("cell holds error {val_str}"),
                    },
                });
            }

            // 2. Stale / missing cached value detection (Item 3: type-aware text comparison & absent-cache check!)
            if let Some(ref f) = formula {
                total_formulas += 1;
                formula_rows_by_col.entry(c).or_default().push(r);

                let cache_is_text = matches!(
                    meta.cell_type.as_deref(),
                    Some("s" | "str" | "inlineStr")
                );
                let cache_is_bool = matches!(meta.cell_type.as_deref(), Some("b"));
                let cache_is_err = matches!(meta.cell_type.as_deref(), Some("e"));
                let eval_is_text = matches!(val, Some(LiteralValue::Text(_)));
                let eval_is_bool = matches!(val, Some(LiteralValue::Boolean(_)));
                let eval_is_err = matches!(val, Some(LiteralValue::Error(_)));
                let kind_mismatch = cache_is_text != eval_is_text
                    || cache_is_bool != eval_is_bool
                    || cache_is_err != eval_is_err;

                match meta.cached_value.as_deref() {
                    None => {
                        stale_cache_count += 1;
                        issues.push(AuditIssue {
                            severity: "warning".into(),
                            kind: "missing_cache".into(),
                            sheet: sheet.clone(),
                            cell: a1.clone(),
                            message: format!(
                                "formula {f} has NO cached value on disk (recalculated: '{val_str}'); run `sheetforge recalc`"
                            ),
                        });
                    }
                    Some(cached) => {
                        if cached.is_empty() && !val_str.is_empty() {
                            stale_cache_count += 1;
                            issues.push(AuditIssue {
                                severity: "warning".into(),
                                kind: "missing_cache".into(),
                                sheet: sheet.clone(),
                                cell: a1.clone(),
                                message: format!(
                                    "formula {f} has empty cached value on disk (recalculated: '{val_str}'); run `sheetforge recalc`"
                                ),
                            });
                        } else if kind_mismatch
                            || !values_equivalent_typed(cached, &val_str, cache_is_text, cache_is_bool)
                        {
                            stale_cache_count += 1;
                            issues.push(AuditIssue {
                                severity: "warning".into(),
                                kind: "stale_cache".into(),
                                sheet: sheet.clone(),
                                cell: a1.clone(),
                                message: format!(
                                    "stale cache on disk: stored '{cached}' (type={:?}) != recalculated '{val_str}' (formula: {f})",
                                    meta.cell_type.as_deref().unwrap_or("n")
                                ),
                            });
                        }
                    }
                }
            } else if matches!(val, Some(LiteralValue::Number(_) | LiteralValue::Int(_))) {
                numeric_rows_by_col
                    .entry(c)
                    .or_default()
                    .push((r, val_str.clone()));
            }

            // 3. Column-width overflow / ### truncation risk
            if matches!(val, Some(LiteralValue::Number(_) | LiteralValue::Int(_)))
                && let Some(width) = xml_info.col_widths.get(&c)
            {
                let display_len = val_str.len() as f64;
                if display_len > *width + 0.5 {
                    overflow_risk_count += 1;
                    issues.push(AuditIssue {
                        severity: "warning".into(),
                        kind: "overflow_risk".into(),
                        sheet: sheet.clone(),
                        cell: a1,
                        message: format!(
                            "value '{val_str}' ({} chars) may render as ### in column width {:.1}",
                            val_str.len(),
                            width
                        ),
                    });
                }
            }
        }

        // 4. Hardcoded override inside a formula column (classic broken-drag bug)
        for (col, f_rows) in &formula_rows_by_col {
            if f_rows.len() < 3 {
                continue;
            }
            let min_r = *f_rows.first().unwrap();
            let max_fr = *f_rows.last().unwrap();
            if let Some(nums) = numeric_rows_by_col.get(col) {
                for (r, v) in nums {
                    if *r > min_r && *r < max_fr {
                        hardcoded_override_count += 1;
                        issues.push(AuditIssue {
                            severity: "warning".into(),
                            kind: "hardcoded_override".into(),
                            sheet: sheet.clone(),
                            cell: format_a1(*r, *col),
                            message: format!(
                                "hardcoded number '{v}' sits inside a formula column (rows {min_r}..{max_fr})"
                            ),
                        });
                    }
                }
            }
        }
    }

    let healthy = error_count == 0 && stale_cache_count == 0;
    Ok(AuditReport {
        path: path.display().to_string(),
        elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
        total_formulas,
        error_count,
        stale_cache_count,
        hardcoded_override_count,
        overflow_risk_count,
        healthy,
        issues,
    })
}

fn values_equivalent_typed(cached: &str, calc: &str, cache_is_text: bool, cache_is_bool: bool) -> bool {
    if cache_is_bool {
        return (cached == "1" && calc == "TRUE")
            || (cached == "0" && calc == "FALSE")
            || cached == calc;
    }
    if cached == calc {
        return true;
    }
    // Item 3: NEVER numerically coerce text values ("003" != "3")!
    if cache_is_text {
        return false;
    }
    if let (Ok(a), Ok(b)) = (cached.parse::<f64>(), calc.parse::<f64>()) {
        return (a - b).abs() <= 1e-6 * a.abs().max(b.abs()).max(1.0);
    }
    false
}

#[derive(Debug, Clone, Serialize)]
pub struct VerifyMismatch {
    pub sheet: String,
    pub cell: String,
    pub formula: String,
    pub excel_cached: String,
    pub sheetforge_eval: String,
    pub abs_diff: Option<f64>,
    pub rel_diff: Option<f64>,
    pub kind: String,
}

#[derive(Debug, Clone, Serialize)]
pub struct VerifyTimings {
    pub preflight_ms: f64,
    pub xml_meta_ms: f64,
    pub graph_build_ms: f64,
    pub first_eval_ms: f64,
    pub cache_compare_ms: f64,
}

#[derive(Debug, Clone, Serialize)]
pub struct VerifyReport {
    pub path: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub stored_by: Option<String>,
    pub verdict: String,
    pub recommendation: String,
    pub tolerance: f64,
    pub rel_diff_floor: f64,
    pub total_formulas: usize,
    pub compared_formulas: usize,
    pub exact_matches: usize,
    pub within_tolerance: usize,
    pub mismatches: usize,
    pub uncached_formulas: usize,
    pub excluded_unparseable_formulas: usize,
    pub excluded_without_cache: usize,
    pub compat_warnings: usize,
    pub max_abs_diff: f64,
    pub max_rel_diff: f64,
    pub worst_mismatch: Option<VerifyMismatch>,
    pub top_mismatches: Vec<VerifyMismatch>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub auto_heals: Vec<AutoHealNote>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub lenient_defects_bypassed: Vec<PreflightDefect>,
    pub timings: VerifyTimings,
    pub elapsed_ms: f64,
}

/// Compare every formula cell's stored cached `<v>` value on disk against a fresh in-memory
/// Sheetforge recalculation, returning exact parity stats, phase timings, worst deltas, and a
/// SAFE / CAUTION / USE_NO_RECALC verdict.
pub fn verify_file(path: &Path, tolerance: f64, max_mismatches: usize) -> Result<VerifyReport> {
    let t0 = Instant::now();
    if !is_xlsx_family(path) {
        bail!("verify requires .xlsx/.xlsm; run `sheetforge convert` first");
    }
    if !tolerance.is_finite() || tolerance < 0.0 {
        bail!("invalid --tol value '{tolerance}': tolerance must be a finite number >= 0");
    }
    let bytes = std::fs::read(path)
        .with_context(|| format!("failed to read '{}'", path.display()))?;

    let (mut wb, preflight, graph_build_ms) = open_preserving_with_preflight(
        &bytes,
        "failed to open workbook for verify",
        is_lenient_mode(),
        true,
    )?;

    let t_xml = Instant::now();
    let xml_sheets = parse_all_sheets_xml_meta(&preflight.normalized_bytes)?;
    let xml_meta_ms = t_xml.elapsed().as_secs_f64() * 1000.0;

    let t_eval = Instant::now();
    wb.evaluate_all()
        .map_err(|e| explain_recalc_err("evaluation failed during verify", e))?;
    let first_eval_ms = t_eval.elapsed().as_secs_f64() * 1000.0;

    let t_cmp = Instant::now();
    let excluded_unparseable_formulas = preflight.excluded_unparseable_cells.len();
    let excluded_without_cache = preflight.excluded_without_cache_cells.len();
    // C3 FIX: total_formulas MUST include excluded unparseable formulas so partial coverage
    // never collapses to `0/0 -> SAFE`!
    let mut total_formulas = excluded_unparseable_formulas;
    let mut compared_formulas = 0usize;
    let mut exact_matches = 0usize;
    let mut within_tolerance = 0usize;
    let mut uncached_formulas = 0usize;
    let compat_warnings = 0usize;
    let mut max_abs_diff = 0.0f64;
    let mut max_rel_diff = 0.0f64;
    let mut all_mismatches: Vec<VerifyMismatch> = Vec::new();

    for (sheet, xml_info) in &xml_sheets {
        for (&(r, c), meta) in &xml_info.cells {
            if preflight
                .excluded_unparseable_cells
                .contains(&(sheet.clone(), r, c))
            {
                continue;
            }
            let Some(raw_f) = wb.get_formula(sheet, r, c) else {
                continue;
            };
            total_formulas += 1;
            let formula = if raw_f.starts_with('=') {
                raw_f
            } else {
                format!("={raw_f}")
            };

            let eval_val = wb.get_value(sheet, r, c);
            let eval_str = eval_val.as_ref().map(format_literal).unwrap_or_default();

            let cache_is_text = matches!(
                meta.cell_type.as_deref(),
                Some("s" | "str" | "inlineStr")
            );
            let cache_is_bool = matches!(meta.cell_type.as_deref(), Some("b"));
            let cache_is_err = matches!(meta.cell_type.as_deref(), Some("e"));
            let eval_is_text = matches!(eval_val, Some(LiteralValue::Text(_)));
            let eval_is_bool = matches!(eval_val, Some(LiteralValue::Boolean(_)));
            let eval_is_err = matches!(eval_val, Some(LiteralValue::Error(_)));
            let is_text = cache_is_text || eval_is_text;
            let kind_mismatch = cache_is_text != eval_is_text
                || cache_is_bool != eval_is_bool
                || cache_is_err != eval_is_err;

            let Some(ref cached_raw) = meta.cached_value else {
                uncached_formulas += 1;
                continue;
            };
            if cached_raw.is_empty() && !is_text {
                uncached_formulas += 1;
                continue;
            }
            let cached_trimmed = cached_raw.trim();

            compared_formulas += 1;

            // Only normalize Excel XML "1"/"0" -> "TRUE"/"FALSE" when the cache is actually Boolean (`t="b"`)!
            let cached_norm = if cache_is_bool {
                match cached_trimmed {
                    "1" => "TRUE",
                    "0" => "FALSE",
                    other => other,
                }
            } else {
                cached_raw.as_str()
            };

            if kind_mismatch {
                all_mismatches.push(VerifyMismatch {
                    sheet: sheet.clone(),
                    cell: format_a1(r, c),
                    formula,
                    excel_cached: format!(
                        "{cached_norm} (type={})",
                        meta.cell_type.as_deref().unwrap_or("n")
                    ),
                    sheetforge_eval: eval_str,
                    abs_diff: None,
                    rel_diff: None,
                    kind: "type_diff".into(),
                });
                continue;
            }

            // Item 3: NEVER numerically coerce text values ("003" vs "3")!
            if !is_text
                && let (Ok(c_num), Some(e_num)) = (
                    cached_trimmed.parse::<f64>(),
                    match eval_val {
                        Some(LiteralValue::Number(n)) => Some(n),
                        Some(LiteralValue::Int(i)) => Some(i as f64),
                        _ => eval_str.trim().parse::<f64>().ok(),
                    },
                )
            {
                let abs_d = (c_num - e_num).abs();
                let mag = c_num.abs().max(e_num.abs());
                let rel_d = if mag >= REL_DIFF_ABS_FLOOR {
                    abs_d / mag
                } else {
                    0.0
                };
                if abs_d > max_abs_diff {
                    max_abs_diff = abs_d;
                }
                if mag >= REL_DIFF_ABS_FLOOR && rel_d > max_rel_diff {
                    max_rel_diff = rel_d;
                }
                // M7 FIX: When tolerance == 0.0, require exact bitwise numeric equality (`abs_d == 0.0`).
                let exact_thresh = if tolerance == 0.0 { 0.0 } else { 1e-12_f64.min(tolerance) };
                if abs_d <= exact_thresh {
                    exact_matches += 1;
                } else if abs_d <= tolerance || (mag >= REL_DIFF_ABS_FLOOR && rel_d <= tolerance) {
                    within_tolerance += 1;
                } else {
                    all_mismatches.push(VerifyMismatch {
                        sheet: sheet.clone(),
                        cell: format_a1(r, c),
                        formula,
                        excel_cached: cached_norm.to_string(),
                        sheetforge_eval: eval_str,
                        abs_diff: Some(abs_d),
                        rel_diff: if mag >= REL_DIFF_ABS_FLOOR {
                            Some(rel_d)
                        } else {
                            None
                        },
                        kind: "numeric_diff".into(),
                    });
                }
            } else if cached_norm == eval_str {
                exact_matches += 1;
            } else {
                let kind = if eval_str.starts_with('#') || cached_norm.starts_with('#') {
                    "error_diff"
                } else {
                    "value_diff"
                };
                all_mismatches.push(VerifyMismatch {
                    sheet: sheet.clone(),
                    cell: format_a1(r, c),
                    formula,
                    excel_cached: cached_norm.to_string(),
                    sheetforge_eval: eval_str,
                    abs_diff: None,
                    rel_diff: None,
                    kind: kind.into(),
                });
            }
        }
    }

    all_mismatches.sort_by(|a, b| {
        let score = |m: &VerifyMismatch| -> (u8, f64) {
            match m.abs_diff {
                Some(d) => (0, d),
                None => (1, f64::INFINITY),
            }
        };
        let sa = score(a);
        let sb = score(b);
        sb.0.cmp(&sa.0)
            .then_with(|| sb.1.partial_cmp(&sa.1).unwrap_or(std::cmp::Ordering::Equal))
            .then_with(|| a.sheet.cmp(&b.sheet))
            .then_with(|| a.cell.cmp(&b.cell))
    });

    let cache_compare_ms = t_cmp.elapsed().as_secs_f64() * 1000.0;
    let mismatch_count = all_mismatches.len();
    let worst_mismatch = all_mismatches.first().cloned();
    let top_mismatches: Vec<VerifyMismatch> =
        all_mismatches.into_iter().take(max_mismatches).collect();

    let writer_note = preflight
        .stored_by
        .as_deref()
        .map(|w| format!(" (stored by: {w})"))
        .unwrap_or_default();
    let excl_note = if excluded_unparseable_formulas > 0 {
        if excluded_without_cache > 0 {
            format!(
                "; {excluded_unparseable_formulas} unparseable formula(s) excluded under --lenient ({excluded_without_cache} lacked stored cache and evaluated as #VALUE!)"
            )
        } else {
            format!("; {excluded_unparseable_formulas} unparseable formula(s) excluded under --lenient")
        }
    } else {
        String::new()
    };

    // C3 FIX: NEVER certify SAFE when coverage is incomplete (excluded formulas, bypassed
    // structural defects, uncached formulas, or 0 compared formulas out of >0 total)!
    let has_bypassed_defects = !preflight.defects.is_empty();
    let (verdict, recommendation) = if mismatch_count > 0 {
        (
            "USE_NO_RECALC".to_string(),
            format!(
                "{mismatch_count} of {compared_formulas} compared formula(s) diverged from the stored values{writer_note} (max abs diff {max_abs_diff:.4e}{excl_note}). Use `sheetforge patch --no-recalc` for surgical edits, or inspect top_mismatches before recalculating."
            ),
        )
    } else if compared_formulas == 0 && total_formulas > 0 {
        (
            "CAUTION".to_string(),
            format!(
                "Incomplete verification: 0/{total_formulas} formula(s) could be compared against stored cached values{writer_note}{excl_note}. Cannot certify full native recalculation safety."
            ),
        )
    } else if excluded_unparseable_formulas > 0 || has_bypassed_defects || uncached_formulas > 0 {
        let mut caveats = Vec::new();
        if excluded_unparseable_formulas > 0 {
            caveats.push(format!("{excluded_unparseable_formulas} unparseable formula(s) excluded"));
        }
        if excluded_without_cache > 0 {
            caveats.push(format!("{excluded_without_cache} excluded cell(s) had no stored cache (#VALUE!)"));
        }
        if uncached_formulas > 0 {
            caveats.push(format!("{uncached_formulas} formula(s) lacked stored caches"));
        }
        if has_bypassed_defects && excluded_unparseable_formulas == 0 {
            caveats.push(format!("{} structural workbook defect group(s) bypassed under --lenient", preflight.defects.len()));
        }
        (
            "CAUTION".to_string(),
            format!(
                "Partial parity: {compared_formulas}/{total_formulas} formula(s) matched the stored values{writer_note} within {tolerance:e} (0 mismatches, max_abs_diff: {max_abs_diff:.3e}), but coverage is incomplete ({}). Review lenient_defects_bypassed before full recalculation.",
                caveats.join("; ")
            ),
        )
    } else {
        (
            "SAFE".to_string(),
            format!(
                "100% parity: {compared_formulas}/{total_formulas} cached formula(s) matched the stored values{writer_note} within {tolerance:e} (exact: {exact_matches}, within_tol: {within_tolerance}, max_abs_diff: {max_abs_diff:.3e}). Safe for full native recalculation."
            ),
        )
    };

    Ok(VerifyReport {
        path: path.display().to_string(),
        stored_by: preflight.stored_by,
        verdict,
        recommendation,
        tolerance,
        rel_diff_floor: REL_DIFF_ABS_FLOOR,
        total_formulas,
        compared_formulas,
        exact_matches,
        within_tolerance,
        mismatches: mismatch_count,
        uncached_formulas,
        excluded_unparseable_formulas,
        excluded_without_cache,
        compat_warnings,
        max_abs_diff,
        max_rel_diff,
        worst_mismatch,
        top_mismatches,
        auto_heals: preflight.auto_heals,
        lenient_defects_bypassed: preflight.defects,
        timings: VerifyTimings {
            preflight_ms: preflight.elapsed_ms,
            xml_meta_ms,
            graph_build_ms,
            first_eval_ms,
            cache_compare_ms,
        },
        elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
    })
}

/// Build visual CellHighlight map from `audit_file` findings for `photo --audit` / MCP `audit_overlay`.
pub fn audit_highlights_for_file(
    path: &Path,
) -> Result<(BTreeMap<(String, u32, u32), CellHighlight>, AuditReport)> {
    let report = audit_file(path)?;
    let mut map = BTreeMap::new();
    for issue in &report.issues {
        if let Ok((r, c)) = crate::address::parse_a1_coords(&issue.cell) {
            let hl = match issue.kind.as_str() {
                "engine_compat_warning" => Some(CellHighlight::AuditCompat),
                "hardcoded_override" => Some(CellHighlight::AuditOverride),
                "stale_cache" | "missing_cache" => Some(CellHighlight::AuditStale),
                _ => None,
            };
            if let Some(h) = hl {
                map.entry((issue.sheet.clone(), r, c)).or_insert(h);
            }
        }
    }
    Ok((map, report))
}

pub fn diff_files(path_a: &Path, path_b: &Path) -> Result<DiffReport> {
    let t0 = Instant::now();
    let map_a = load_semantic_map(path_a)?;
    let map_b = load_semantic_map(path_b)?;

    let mut keys: BTreeSet<(String, u32, u32)> = BTreeSet::new();
    keys.extend(map_a.keys().cloned());
    keys.extend(map_b.keys().cloned());

    let mut diffs = Vec::new();
    for k in keys {
        let (va, fa) = map_a.get(&k).cloned().unwrap_or_else(|| (String::new(), None));
        let (vb, fb) = map_b.get(&k).cloned().unwrap_or_else(|| (String::new(), None));
        if va != vb || fa != fb {
            diffs.push(DiffEntry {
                sheet: k.0,
                cell: format_a1(k.1, k.2),
                value_a: va,
                value_b: vb,
                formula_a: fa,
                formula_b: fb,
            });
        }
    }

    Ok(DiffReport {
        file_a: path_a.display().to_string(),
        file_b: path_b.display().to_string(),
        elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
        total_differences: diffs.len(),
        differences: diffs,
    })
}

fn load_semantic_map(path: &Path) -> Result<BTreeMap<(String, u32, u32), (String, Option<String>)>> {
    validate_xlsx_path_safety(path)?;
    let mut wb = open_workbook_auto(path)
        .with_context(|| format!("failed to open '{}'", path.display()))?;
    let mut out = BTreeMap::new();
    for sheet in wb.sheet_names().to_vec() {
        let vals = wb.worksheet_range(&sheet).ok();
        let forms = wb.worksheet_formula(&sheet).ok();

        if let Some(r) = vals {
            let (sr, sc) = r.start().unwrap_or((0, 0));
            for (ri, row) in r.rows().enumerate() {
                for (ci, cell) in row.iter().enumerate() {
                    let s = format_calamine_data(cell);
                    if !s.is_empty() {
                        out.insert((sheet.clone(), sr + ri as u32 + 1, sc + ci as u32 + 1), (s, None));
                    }
                }
            }
        }
        if let Some(fr) = forms {
            let (sr, sc) = fr.start().unwrap_or((0, 0));
            for (ri, row) in fr.rows().enumerate() {
                for (ci, f) in row.iter().enumerate() {
                    if !f.is_empty() {
                        let norm = if f.starts_with('=') { f.clone() } else { format!("={f}") };
                        let entry = out
                            .entry((sheet.clone(), sr + ri as u32 + 1, sc + ci as u32 + 1))
                            .or_insert_with(|| (String::new(), None));
                        entry.1 = Some(norm);
                    }
                }
            }
        }
    }
    Ok(out)
}

#[allow(dead_code)]
pub fn render_file(
    path: &Path,
    range_spec: Option<&str>,
    out_path: &Path,
    show_formulas: bool,
) -> Result<RenderReport> {
    render_file_with_highlights(path, range_spec, out_path, show_formulas, None)
}

pub fn render_file_with_highlights(
    path: &Path,
    range_spec: Option<&str>,
    out_path: &Path,
    show_formulas: bool,
    highlights: Option<&BTreeMap<(String, u32, u32), CellHighlight>>,
) -> Result<RenderReport> {
    render_file_with_prefs(path, range_spec, out_path, show_formulas, highlights, RenderPrefs::default())
}

pub fn render_file_with_prefs(
    path: &Path,
    range_spec: Option<&str>,
    out_path: &Path,
    show_formulas: bool,
    highlights: Option<&BTreeMap<(String, u32, u32), CellHighlight>>,
    prefs: RenderPrefs,
) -> Result<RenderReport> {
    let t0 = Instant::now();
    let (grid, range_str, formulas_shown, errors_shown, overflow_risks_shown) =
        build_render_grid(path, range_spec, show_formulas, highlights, prefs)?;
    let fmt = write_render_output(&grid, out_path)?;
    Ok(RenderReport {
        input_path: path.display().to_string(),
        output_path: out_path.display().to_string(),
        format: fmt,
        range: range_str,
        formulas_shown,
        errors_shown,
        overflow_risks_shown,
        elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
    })
}

/// Render EVERY visible worksheet in a workbook into a single multi-page vector PDF board pack.
pub fn render_all_sheets_pdf_with_prefs(
    path: &Path,
    out_path: &Path,
    show_formulas: bool,
    highlights: Option<&BTreeMap<(String, u32, u32), CellHighlight>>,
    prefs: RenderPrefs,
) -> Result<RenderReport> {
    let t0 = Instant::now();
    let info = inspect_file(path)?;
    if info.sheets.is_empty() {
        bail!("workbook has no sheets");
    }
    let mut grids = Vec::new();
    let mut total_formulas = 0usize;
    let mut total_errors = 0usize;
    let mut total_overflow = 0usize;

    for s in &info.sheets {
        if s.non_empty_cells == 0 {
            continue;
        }
        let (grid, _, f, e, o) =
            build_render_grid(path, Some(&s.name), show_formulas, highlights, prefs.clone())?;
        grids.push(grid);
        total_formulas += f;
        total_errors += e;
        total_overflow += o;
    }
    if grids.is_empty() {
        let (grid, _, f, e, o) = build_render_grid(
            path,
            Some(&info.sheets[0].name),
            show_formulas,
            highlights,
            prefs,
        )?;
        grids.push(grid);
        total_formulas += f;
        total_errors += e;
        total_overflow += o;
    }

    let pages = crate::render::write_multipage_pdf(&grids, out_path)?;
    Ok(RenderReport {
        input_path: path.display().to_string(),
        output_path: out_path.display().to_string(),
        format: format!("pdf ({pages} pages)"),
        range: format!("{pages} sheet(s)"),
        formulas_shown: total_formulas,
        errors_shown: total_errors,
        overflow_risks_shown: total_overflow,
        elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
    })
}

#[allow(dead_code)]
pub fn photo_png_bytes(
    path: &Path,
    range_spec: Option<&str>,
    show_formulas: bool,
    highlights: Option<&BTreeMap<(String, u32, u32), CellHighlight>>,
) -> Result<(Vec<u8>, RenderReport)> {
    photo_png_bytes_with_prefs(path, range_spec, show_formulas, highlights, RenderPrefs::default())
}

pub fn photo_png_bytes_with_prefs(
    path: &Path,
    range_spec: Option<&str>,
    show_formulas: bool,
    highlights: Option<&BTreeMap<(String, u32, u32), CellHighlight>>,
    prefs: RenderPrefs,
) -> Result<(Vec<u8>, RenderReport)> {
    let t0 = Instant::now();
    let (grid, range_str, formulas_shown, errors_shown, overflow_risks_shown) =
        build_render_grid(path, range_spec, show_formulas, highlights, prefs)?;
    let bytes = render_grid_to_png_bytes(&grid)?;
    let report = RenderReport {
        input_path: path.display().to_string(),
        output_path: "<inline-png>".to_string(),
        format: "png".to_string(),
        range: range_str,
        formulas_shown,
        errors_shown,
        overflow_risks_shown,
        elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
    };
    Ok((bytes, report))
}

fn build_render_grid(
    path: &Path,
    range_spec: Option<&str>,
    show_formulas: bool,
    highlights: Option<&BTreeMap<(String, u32, u32), CellHighlight>>,
    prefs: RenderPrefs,
) -> Result<(RenderGrid, String, usize, usize, usize)> {
    validate_xlsx_path_safety(path)?;
    let mut wb = open_workbook_auto(path)
        .with_context(|| format!("failed to open '{}'", path.display()))?;
    let sheet_names = wb.sheet_names().to_vec();
    if sheet_names.is_empty() {
        bail!("workbook has no sheets");
    }

    let parsed = match range_spec {
        Some(s) => parse_range_ref(s)?,
        None => crate::address::RangeRef {
            sheet: Some(sheet_names[0].clone()),
            start_row: 1,
            start_col: 1,
            end_row: 0,
            end_col: 0,
        },
    };
    let sheet_name = parsed.sheet.unwrap_or_else(|| sheet_names[0].clone());

    let (col_widths, row_heights, xml_cells, merged_ranges, style_reg) = if is_xlsx_family(path) {
        let bytes = std::fs::read(path)?;
        let styles = StyleRegistry::from_xlsx_bytes(&bytes);
        let sheets_meta = parse_all_sheets_xml_meta(&bytes).ok();
        let sheet_meta = sheets_meta.and_then(|mut m| m.remove(&sheet_name));
        match sheet_meta {
            Some(s) => (s.col_widths, s.row_heights, s.cells, s.merged_ranges, styles),
            None => (BTreeMap::new(), BTreeMap::new(), BTreeMap::new(), Vec::new(), styles),
        }
    } else {
        (BTreeMap::new(), BTreeMap::new(), BTreeMap::new(), Vec::new(), StyleRegistry::default())
    };

    let range = wb
        .worksheet_range(&sheet_name)
        .with_context(|| format!("sheet '{sheet_name}' not found"))?;
    let forms = wb.worksheet_formula(&sheet_name).ok();

    let (sr, sc) = range.start().unwrap_or((0, 0));
    let (h, w) = range.get_size();
    let r1 = parsed.start_row.max(1);
    let c1 = parsed.start_col.max(1);
    let r2 = if parsed.end_row == 0 {
        (sr + h as u32).max(1).min(r1 + 59)
    } else {
        parsed.end_row
    };
    let c2 = if parsed.end_col == 0 {
        (sc + w as u32).max(1).min(c1 + 25)
    } else {
        parsed.end_col
    };

    let mut cells = BTreeMap::new();
    let mut formulas_shown = 0usize;
    let mut errors_shown = 0usize;
    let mut overflow_risks_shown = 0usize;

    for r in r1..=r2 {
        for c in c1..=c2 {
            let raw = range.get_value((r - 1, c - 1));
            let style_idx = xml_cells.get(&(r, c)).and_then(|m| m.style_idx);
            let display = match raw {
                Some(Data::Int(i)) => style_reg.format_number_for_style(*i as f64, style_idx),
                Some(Data::Float(f)) => style_reg.format_number_for_style(*f, style_idx),
                Some(Data::DateTime(dt)) => style_reg.format_date_for_style(dt.as_f64(), style_idx),
                Some(other) => format_calamine_data(other),
                None => String::new(),
            };
            let is_number = matches!(raw, Some(Data::Int(_) | Data::Float(_)));
            let is_error = matches!(raw, Some(Data::Error(_)));
            let formula = forms
                .as_ref()
                .and_then(|fg| fg.get_value((r - 1, c - 1)))
                .filter(|s| !s.is_empty())
                .map(|s| if s.starts_with('=') { s.clone() } else { format!("={s}") });

            let overflow_risk = is_number
                && col_widths
                    .get(&c)
                    .map(|cw| display.len() as f64 > *cw + 0.5)
                    .unwrap_or(false);

            let highlight = highlights.and_then(|hmap| hmap.get(&(sheet_name.clone(), r, c)).copied());

            if formula.is_some() {
                formulas_shown += 1;
            }
            if is_error {
                errors_shown += 1;
            }
            if overflow_risk {
                overflow_risks_shown += 1;
            }

            let visual = style_reg.visual_style(style_idx);
            let has_visual_box = visual.bg_color.is_some()
                || visual.border_top.is_some()
                || visual.border_bottom.is_some()
                || visual.border_left.is_some()
                || visual.border_right.is_some();

            if !display.is_empty() || formula.is_some() || highlight.is_some() || has_visual_box {
                cells.insert(
                    (r, c),
                    RenderCell {
                        display,
                        formula,
                        is_number,
                        is_error,
                        overflow_risk,
                        highlight,
                        visual,
                    },
                );
            }
        }
    }

    let title = path
        .file_name()
        .and_then(|s| s.to_str())
        .unwrap_or("workbook")
        .to_string();
    let range_str = format!("{}!{}:{}", sheet_name, format_a1(r1, c1), format_a1(r2, c2));

    let grid = RenderGrid {
        title,
        sheet: sheet_name,
        start_row: r1,
        start_col: c1,
        end_row: r2,
        end_col: c2,
        cells,
        col_widths,
        row_heights,
        merged_ranges,
        show_formulas,
        prefs,
    };

    Ok((grid, range_str, formulas_shown, errors_shown, overflow_risks_shown))
}

pub fn convert_file(
    input: &Path,
    output: &Path,
    sheet_filter: Option<&str>,
) -> Result<ConvertReport> {
    let t0 = Instant::now();
    let in_ext = file_ext(input);
    let out_ext = file_ext(output);

    validate_xlsx_path_safety(input)?;
    let mut wb = open_workbook_auto(input)
        .with_context(|| format!("failed to open '{}'", input.display()))?;
    let all_sheets = wb.sheet_names().to_vec();
    let sheets: Vec<String> = match sheet_filter {
        Some(name) => vec![name.to_string()],
        None => all_sheets,
    };

    match out_ext.as_str() {
        "xlsx" => {
            let mut out_wb = Workbook::new();
            let wants_sheet1 = sheets.iter().any(|s| s == "Sheet1");
            for s in &sheets {
                if !out_wb.has_sheet(s) {
                    out_wb
                        .add_sheet(s)
                        .map_err(|e| anyhow::anyhow!("add_sheet '{s}': {e}"))?;
                }
                let forms = wb.worksheet_formula(s).ok();
                if let Ok(range) = wb.worksheet_range(s) {
                    let (sr, sc) = range.start().unwrap_or((0, 0));
                    for (ri, row) in range.rows().enumerate() {
                        for (ci, cell) in row.iter().enumerate() {
                            let r = sr + ri as u32 + 1;
                            let c = sc + ci as u32 + 1;
                            let f = forms
                                .as_ref()
                                .and_then(|fg| fg.get_value((r - 1, c - 1)))
                                .filter(|x| !x.is_empty());
                            if let Some(formula) = f {
                                let with_eq = if formula.starts_with('=') {
                                    formula.clone()
                                } else {
                                    format!("={formula}")
                                };
                                out_wb
                                    .set_formula(s, r, c, &with_eq)
                                    .map_err(|e| anyhow::anyhow!("set_formula: {e}"))?;
                            } else {
                                match cell {
                                    Data::Empty => {}
                                    Data::Int(i) => {
                                        out_wb.set_value(s, r, c, LiteralValue::Int(*i)).ok();
                                    }
                                    Data::Float(n) => {
                                        out_wb.set_value(s, r, c, LiteralValue::Number(*n)).ok();
                                    }
                                    Data::String(t) => {
                                        out_wb.set_value(s, r, c, LiteralValue::Text(t.clone())).ok();
                                    }
                                    Data::Bool(b) => {
                                        out_wb.set_value(s, r, c, LiteralValue::Boolean(*b)).ok();
                                    }
                                    Data::DateTime(dt) => {
                                        out_wb
                                            .set_value(s, r, c, LiteralValue::Number(dt.as_f64()))
                                            .ok();
                                    }
                                    other => {
                                        out_wb
                                            .set_value(s, r, c, LiteralValue::Text(format_calamine_data(other)))
                                            .ok();
                                    }
                                }
                            }
                        }
                    }
                }
            }
            if !wants_sheet1 && out_wb.has_sheet("Sheet1") && !sheets.is_empty() {
                let _ = out_wb.delete_sheet("Sheet1");
            }
            let raw_xlsx = out_wb
                .to_xlsx_bytes()
                .map_err(|e| anyhow::anyhow!("xlsx write failed: {e}"))?;
            // Immediately recalculate so cached values are populated on disk
            let final_bytes = recalculate_xlsx_bytes_extended(&raw_xlsx, "recalc after convert")
                .map(|(r, _, _)| r.bytes)
                .unwrap_or(raw_xlsx);
            atomic_write_bytes(output, &final_bytes)?;
        }
        "csv" => {
            let s = sheets
                .first()
                .ok_or_else(|| anyhow::anyhow!("no sheet to export"))?;
            let range = wb.worksheet_range(s)?;
            let mut csv = String::new();
            for row in range.rows() {
                let line: Vec<String> = row
                    .iter()
                    .map(|c| {
                        let v = format_calamine_data(c);
                        if v.contains(',') || v.contains('"') || v.contains('\n') {
                            format!("\"{}\"", v.replace('"', "\"\""))
                        } else {
                            v
                        }
                    })
                    .collect();
                csv.push_str(&line.join(","));
                csv.push('\n');
            }
            std::fs::write(output, csv)?;
        }
        "json" => {
            let mut map: BTreeMap<String, Vec<Vec<String>>> = BTreeMap::new();
            for s in &sheets {
                if let Ok(range) = wb.worksheet_range(s) {
                    let rows = range
                        .rows()
                        .map(|r| r.iter().map(format_calamine_data).collect())
                        .collect();
                    map.insert(s.clone(), rows);
                }
            }
            std::fs::write(output, serde_json::to_string_pretty(&map)?)?;
        }
        "md" => {
            let mut md = String::new();
            for s in &sheets {
                if let Ok(range) = wb.worksheet_range(s) {
                    md.push_str(&format!("## {s}\n\n"));
                    let rows: Vec<Vec<String>> = range
                        .rows()
                        .map(|r| r.iter().map(format_calamine_data).collect())
                        .collect();
                    md.push_str(&format_markdown_table(&rows));
                    md.push('\n');
                }
            }
            std::fs::write(output, md)?;
        }
        other => bail!("unsupported output format '.{other}': use .xlsx, .csv, .json, or .md"),
    }

    Ok(ConvertReport {
        input_path: input.display().to_string(),
        output_path: output.display().to_string(),
        input_format: in_ext,
        output_format: out_ext,
        sheets_converted: sheets.len(),
        elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
    })
}

pub fn create_from_spec(spec: &CreateSpec, output: &Path) -> Result<CreateReport> {
    let t0 = Instant::now();
    let mut wb = Workbook::new();
    let wants_sheet1 = spec.sheets.iter().any(|s| s.name == "Sheet1");
    let mut sheet_styles: BTreeMap<String, SheetStyleSpec> = BTreeMap::new();
    let mut col_content_widths: BTreeMap<String, BTreeMap<u32, usize>> = BTreeMap::new();

    for sheet in &spec.sheets {
        if !wb.has_sheet(&sheet.name) {
            wb.add_sheet(&sheet.name)
                .map_err(|e| anyhow::anyhow!("add_sheet '{}': {e}", sheet.name))?;
        }

        let wmap = col_content_widths.entry(sheet.name.clone()).or_default();
        for (r_idx, row) in sheet.rows.iter().enumerate() {
            for (c_idx, val) in row.iter().enumerate() {
                let c = c_idx as u32 + 1;
                let est_len = match val {
                    serde_json::Value::String(s) if !s.starts_with('=') => s.chars().count(),
                    serde_json::Value::Number(_) => 14,
                    _ => 12,
                };
                let entry = wmap.entry(c).or_insert(10);
                *entry = (*entry).max(est_len);
                write_json_cell(&mut wb, &sheet.name, r_idx as u32 + 1, c, val)?;
            }
        }
        for (a1, val) in &sheet.cells {
            let cref = parse_cell_ref(a1)?;
            let est_len = match val {
                serde_json::Value::String(s) if !s.starts_with('=') => s.chars().count(),
                _ => 14,
            };
            let entry = wmap.entry(cref.col).or_insert(10);
            *entry = (*entry).max(est_len);
            write_json_cell(&mut wb, &sheet.name, cref.row, cref.col, val)?;
        }

        if let Some(style) = &sheet.style {
            sheet_styles.insert(sheet.name.clone(), style.clone());
        }
    }

    if !wants_sheet1 && wb.has_sheet("Sheet1") && !spec.sheets.is_empty() {
        let _ = wb.delete_sheet("Sheet1");
    }

    let raw_xlsx = wb
        .to_xlsx_bytes()
        .map_err(|e| anyhow::anyhow!("failed to serialize xlsx: {e}"))?;
    let styled_xlsx = apply_create_styles(
        &raw_xlsx,
        &sheet_styles,
        &col_content_widths,
        spec.theme.as_deref(),
        spec.font_name.as_deref(),
        spec.font_size,
    )?;
    let (recalc, _, _) =
        recalculate_xlsx_bytes_extended(&styled_xlsx, "failed to evaluate newly created workbook")?;
    atomic_write_bytes(output, &recalc.bytes)?;

    Ok(CreateReport {
        output_path: output.display().to_string(),
        sheets_created: spec.sheets.len(),
        formulas_calculated: recalc.formula_cells,
        elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
    })
}

fn write_json_cell(
    wb: &mut Workbook,
    sheet: &str,
    row: u32,
    col: u32,
    val: &serde_json::Value,
) -> Result<()> {
    match val {
        serde_json::Value::Null => {}
        serde_json::Value::Bool(b) => {
            wb.set_value(sheet, row, col, LiteralValue::Boolean(*b))
                .map_err(|e| anyhow::anyhow!("set_value: {e}"))?;
        }
        serde_json::Value::Number(n) => {
            if let Some(i) = n.as_i64() {
                wb.set_value(sheet, row, col, LiteralValue::Int(i))
                    .map_err(|e| anyhow::anyhow!("set_value: {e}"))?;
            } else if let Some(f) = n.as_f64() {
                wb.set_value(sheet, row, col, LiteralValue::Number(f))
                    .map_err(|e| anyhow::anyhow!("set_value: {e}"))?;
            }
        }
        serde_json::Value::String(s) => {
            if s.starts_with('=') {
                wb.set_formula(sheet, row, col, s)
                    .map_err(|e| anyhow::anyhow!("set_formula: {e}"))?;
            } else {
                wb.set_value(sheet, row, col, LiteralValue::Text(s.clone()))
                    .map_err(|e| anyhow::anyhow!("set_value: {e}"))?;
            }
        }
        other => {
            wb.set_value(sheet, row, col, LiteralValue::Text(other.to_string()))
                .map_err(|e| anyhow::anyhow!("set_value: {e}"))?;
        }
    }
    Ok(())
}

pub fn format_markdown_table(rows: &[Vec<String>]) -> String {
    if rows.is_empty() {
        return "_(empty)_\n".to_string();
    }
    let width = rows.iter().map(|r| r.len()).max().unwrap_or(0);
    if width == 0 {
        return "_(empty)_\n".to_string();
    }
    let mut out = String::new();
    for (idx, row) in rows.iter().enumerate() {
        out.push('|');
        for c in 0..width {
            let cell = row.get(c).map(|s| s.replace('|', "\\|")).unwrap_or_default();
            out.push(' ');
            out.push_str(&cell);
            out.push_str(" |");
        }
        out.push('\n');
        if idx == 0 {
            out.push('|');
            for _ in 0..width {
                out.push_str(" --- |");
            }
            out.push('\n');
        }
    }
    out
}

fn atomic_write_bytes(dest: &Path, bytes: &[u8]) -> Result<()> {
    let parent = dest.parent().unwrap_or_else(|| Path::new("."));
    if !parent.as_os_str().is_empty() {
        std::fs::create_dir_all(parent)?;
    }
    let file_name = dest
        .file_name()
        .and_then(|s| s.to_str())
        .unwrap_or("sheetforge.tmp");
    let tmp = parent.join(format!(".{file_name}.{}.tmp", std::process::id()));
    std::fs::write(&tmp, bytes)
        .with_context(|| format!("failed to write temp file '{}'", tmp.display()))?;
    std::fs::rename(&tmp, dest)
        .with_context(|| format!("failed to atomically move temp file to '{}'", dest.display()))?;
    Ok(())
}

#[derive(Debug, Clone)]
struct SweepValue {
    display: String,
    literal: LiteralValue,
}

/// Exact days in month for Gregorian calendar validation (M5).
fn days_in_month(y: i32, m: u32) -> u32 {
    let leap = (y % 4 == 0 && y % 100 != 0) || (y % 400 == 0);
    match m {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 => if leap { 29 } else { 28 },
        _ => 0,
    }
}

/// Parse a valid ISO calendar date `YYYY-MM-DD` into an Excel 1900-system serial number
/// (with exact Lotus 1900 leap-year offset: `1900-01-01` = 1, `1900-02-28` = 59, `1900-03-01` = 61).
fn parse_iso_date_to_excel_serial(s: &str) -> Option<f64> {
    let parts: Vec<&str> = s.split('-').collect();
    if parts.len() != 3
        || parts[0].len() != 4
        || parts[1].len() != 2
        || parts[2].len() != 2
        || !parts.iter().all(|p| p.bytes().all(|b| b.is_ascii_digit()))
    {
        return None;
    }
    let y: i32 = parts[0].parse().ok()?;
    let m: u32 = parts[1].parse().ok()?;
    let d: u32 = parts[2].parse().ok()?;
    if !(1900..=9999).contains(&y) || !(1..=12).contains(&m) {
        return None;
    }
    let max_d = days_in_month(y, m);
    if d == 0 || d > max_d {
        return None;
    }
    // Howard Hinnant civil-from-days inverse: days since 1970-01-01
    let y_adj = if m <= 2 { y - 1 } else { y };
    let era = if y_adj >= 0 { y_adj } else { y_adj - 399 } / 400;
    let yoe = (y_adj - era * 400) as u32;
    let mp = if m > 2 { m - 3 } else { m + 9 };
    let doy = (153 * mp + 2) / 5 + d - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    let days_since_1970 = era * 146097 + (doe as i32) - 719468;
    // 1900-01-01 is days_since_1970 = -25567 -> serial 1; 1900-02-28 -> 59; 1900-03-01 -> 61 (Lotus bug)
    let serial = if (y, m, d) < (1900, 3, 1) {
        days_since_1970 + 25568
    } else {
        days_since_1970 + 25569
    };
    if serial <= 0 {
        return None;
    }
    Some(serial as f64)
}

/// Split a comma-separated sweep RHS while respecting single/double quoted strings (M5).
fn split_csv_preserving_quotes(rhs: &str) -> Vec<String> {
    let mut tokens = Vec::new();
    let mut cur = String::new();
    let mut in_quote: Option<char> = None;
    let mut chars = rhs.chars().peekable();
    while let Some(ch) = chars.next() {
        match in_quote {
            Some(q) => {
                cur.push(ch);
                if ch == q {
                    if chars.peek() == Some(&q) {
                        cur.push(chars.next().unwrap());
                    } else {
                        in_quote = None;
                    }
                }
            }
            None => {
                if ch == ',' {
                    tokens.push(std::mem::take(&mut cur));
                } else {
                    if (ch == '"' || ch == '\'') && cur.trim().is_empty() {
                        in_quote = Some(ch);
                    }
                    cur.push(ch);
                }
            }
        }
    }
    tokens.push(cur);
    tokens
}

fn parse_sweep_token(raw: &str) -> SweepValue {
    let t = raw.trim();
    // Explicit quotes force text even if numeric/date-like
    if ((t.starts_with('"') && t.ends_with('"')) || (t.starts_with('\'') && t.ends_with('\'')))
        && t.len() >= 2
    {
        let q = t.chars().next().unwrap();
        let inner = &t[1..t.len() - 1];
        let unescaped = if q == '"' {
            inner.replace("\"\"", "\"")
        } else {
            inner.replace("''", "'")
        };
        return SweepValue {
            display: unescaped.clone(),
            literal: LiteralValue::Text(unescaped),
        };
    }
    if let Some(serial) = parse_iso_date_to_excel_serial(t) {
        return SweepValue {
            display: t.to_string(),
            literal: LiteralValue::Number(serial),
        };
    }
    if t.eq_ignore_ascii_case("true") {
        return SweepValue {
            display: "TRUE".into(),
            literal: LiteralValue::Boolean(true),
        };
    }
    if t.eq_ignore_ascii_case("false") {
        return SweepValue {
            display: "FALSE".into(),
            literal: LiteralValue::Boolean(false),
        };
    }
    if let Ok(n) = t.parse::<f64>()
        && n.is_finite()
    {
        return SweepValue {
            display: format_number(n),
            literal: LiteralValue::Number(n),
        };
    }
    SweepValue {
        display: t.to_string(),
        literal: LiteralValue::Text(t.to_string()),
    }
}

fn parse_input_sweep(spec: &str) -> Result<(Option<String>, u32, u32, Vec<SweepValue>)> {
    let (lhs, rhs) = spec
        .split_once('=')
        .ok_or_else(|| anyhow::anyhow!("invalid sweep '{spec}': expected Sheet!A1=v1,v2,v3"))?;
    let cref = parse_cell_ref(lhs)?;
    let vals: Vec<SweepValue> = split_csv_preserving_quotes(rhs)
        .into_iter()
        .map(|tok| parse_sweep_token(&tok))
        .filter(|v| !v.display.is_empty())
        .collect();
    if vals.is_empty() {
        bail!("sweep '{spec}' must contain at least one value");
    }
    Ok((cref.sheet, cref.row, cref.col, vals))
}

fn literal_to_f64(v: Option<LiteralValue>) -> Option<f64> {
    match v {
        Some(LiteralValue::Number(n)) if n.is_finite() => Some(n),
        Some(LiteralValue::Int(i)) => Some(i as f64),
        _ => None,
    }
}

/// Run an in-memory 1D or 2D sensitivity / what-if matrix across live formulas without touching disk.
pub fn whatif_file(
    path: &Path,
    input_a_spec: &str,
    input_b_spec: Option<&str>,
    output_cells: &[String],
) -> Result<WhatIfReport> {
    let t0 = Instant::now();
    if !is_xlsx_family(path) {
        bail!("whatif requires .xlsx/.xlsm (got '.{}')", file_ext(path));
    }
    if output_cells.is_empty() {
        bail!("at least one --output cell is required");
    }

    let bytes = std::fs::read(path)
        .with_context(|| format!("failed to read '{}'", path.display()))?;
    let mut wb = open_preserving_extended(bytes, "failed to open workbook")?;
    let default_sheet = wb
        .sheet_names()
        .into_iter()
        .next()
        .ok_or_else(|| anyhow::anyhow!("workbook has no sheets"))?;

    let (sa_opt, ra, ca, vals_a) = parse_input_sweep(input_a_spec)?;
    let sheet_a = sa_opt.unwrap_or_else(|| default_sheet.clone());
    let label_a = format!("{sheet_a}!{}", format_a1(ra, ca));

    let parsed_outs: Vec<(String, u32, u32, String)> = output_cells
        .iter()
        .map(|s| {
            let c = parse_cell_ref(s)?;
            let sh = c.sheet.unwrap_or_else(|| default_sheet.clone());
            let lbl = format!("{sh}!{}", format_a1(c.row, c.col));
            Ok((sh, c.row, c.col, lbl))
        })
        .collect::<Result<Vec<_>>>()?;

    let mut table = Vec::new();
    let mut scenarios = 0usize;

    if let Some(b_spec) = input_b_spec {
        // 2D sensitivity grid (rows = input A, cols = input B, cells = first output)
        let (sb_opt, rb, cb, vals_b) = parse_input_sweep(b_spec)?;
        let sheet_b = sb_opt.unwrap_or_else(|| default_sheet.clone());
        let label_b = format!("{sheet_b}!{}", format_a1(rb, cb));
        let (out_sh, out_r, out_c, out_lbl) = &parsed_outs[0];

        let mut header = vec![format!("{label_a} \\ {label_b} ({out_lbl})")];
        for vb in &vals_b {
            header.push(vb.display.clone());
        }
        table.push(header);

        for va in &vals_a {
            let mut row = vec![va.display.clone()];
            for vb in &vals_b {
                wb.set_value(&sheet_a, ra, ca, va.literal.clone())
                    .map_err(|e| anyhow::anyhow!("set_value {label_a}: {e}"))?;
                wb.set_value(&sheet_b, rb, cb, vb.literal.clone())
                    .map_err(|e| anyhow::anyhow!("set_value {label_b}: {e}"))?;
                wb.evaluate_all()
                    .map_err(|e| explain_recalc_err("evaluate failed", e))?;
                let out_v = wb
                    .get_value(out_sh, *out_r, *out_c)
                    .as_ref()
                    .map(format_literal)
                    .unwrap_or_default();
                row.push(out_v);
                scenarios += 1;
            }
            table.push(row);
        }

        Ok(WhatIfReport {
            path: path.display().to_string(),
            mode: "2d".into(),
            input_a: label_a,
            input_b: Some(label_b),
            outputs: vec![out_lbl.clone()],
            scenarios_evaluated: scenarios,
            elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
            table,
        })
    } else {
        // 1D sensitivity table (rows = input A values, cols = all requested output cells)
        let mut header = vec![label_a.clone()];
        for (_, _, _, lbl) in &parsed_outs {
            header.push(lbl.clone());
        }
        table.push(header);

        for va in &vals_a {
            wb.set_value(&sheet_a, ra, ca, va.literal.clone())
                .map_err(|e| anyhow::anyhow!("set_value {label_a}: {e}"))?;
            wb.evaluate_all()
                .map_err(|e| explain_recalc_err("evaluate failed", e))?;
            let mut row = vec![va.display.clone()];
            for (sh, r, c, _) in &parsed_outs {
                let out_v = wb
                    .get_value(sh, *r, *c)
                    .as_ref()
                    .map(format_literal)
                    .unwrap_or_default();
                row.push(out_v);
            }
            table.push(row);
            scenarios += 1;
        }

        Ok(WhatIfReport {
            path: path.display().to_string(),
            mode: "1d".into(),
            input_a: label_a,
            input_b: None,
            outputs: parsed_outs.into_iter().map(|x| x.3).collect(),
            scenarios_evaluated: scenarios,
            elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
            table,
        })
    }
}

/// Numerical Goal Seek: find input value x for `vary_cell` such that `target_cell == target_value`.
pub fn goalseek_file(
    path: &Path,
    target_spec: &str,
    vary_spec: &str,
    tolerance: f64,
    max_iters: usize,
    apply_output: Option<&Path>,
) -> Result<GoalSeekReport> {
    let t0 = Instant::now();
    if !is_xlsx_family(path) {
        bail!("goalseek requires .xlsx/.xlsm (got '.{}')", file_ext(path));
    }

    if !tolerance.is_finite() || tolerance <= 0.0 {
        bail!("invalid --tolerance '{tolerance}': must be a finite number > 0");
    }
    let (target_lhs, target_rhs) = target_spec
        .split_once('=')
        .ok_or_else(|| anyhow::anyhow!("invalid --target '{target_spec}': expected Sheet!A1=number"))?;
    let target_ref = parse_cell_ref(target_lhs)?;
    let target_val: f64 = target_rhs
        .trim()
        .parse()
        .map_err(|_| anyhow::anyhow!("invalid numeric target value '{target_rhs}'"))?;
    if !target_val.is_finite() {
        bail!("invalid --target value '{target_rhs}': must be a finite number");
    }
    let vary_ref = parse_cell_ref(vary_spec)?;

    let bytes = std::fs::read(path)
        .with_context(|| format!("failed to read '{}'", path.display()))?;
    let mut wb = open_preserving_extended(bytes, "failed to open workbook")?;
    let default_sheet = wb
        .sheet_names()
        .into_iter()
        .next()
        .ok_or_else(|| anyhow::anyhow!("workbook has no sheets"))?;

    let t_sheet = target_ref.sheet.unwrap_or_else(|| default_sheet.clone());
    let v_sheet = vary_ref.sheet.unwrap_or_else(|| default_sheet.clone());
    let target_label = format!("{t_sheet}!{}", format_a1(target_ref.row, target_ref.col));
    let vary_label = format!("{v_sheet}!{}", format_a1(vary_ref.row, vary_ref.col));

    wb.evaluate_all()
        .map_err(|e| anyhow::anyhow!("baseline evaluation failed: {e}"))?;
    let initial_input = literal_to_f64(wb.get_value(&v_sheet, vary_ref.row, vary_ref.col)).unwrap_or(0.0);

    let mut eval_residual = |x: f64| -> Result<(f64, f64)> {
        wb.set_value(&v_sheet, vary_ref.row, vary_ref.col, LiteralValue::Number(x))
            .map_err(|e| anyhow::anyhow!("set_value {vary_label}: {e}"))?;
        wb.evaluate_all()
            .map_err(|e| anyhow::anyhow!("evaluate failed: {e}"))?;
        let y = literal_to_f64(wb.get_value(&t_sheet, target_ref.row, target_ref.col))
            .ok_or_else(|| anyhow::anyhow!("target cell {target_label} did not evaluate to a finite number"))?;
        Ok((y, y - target_val))
    };

    let mut x0 = initial_input;
    let (mut y0, mut f0) = eval_residual(x0)?;
    let mut iters = 1usize;

    let mut best_x = x0;
    let mut best_y = y0;
    let mut best_f = f0;

    if f0.abs() > tolerance {
        let step = if x0.abs() > 1e-6 { x0.abs() * 0.05 } else { 1.0 };
        let mut x1 = x0 + step;
        let (mut y1, mut f1) = eval_residual(x1)?;
        iters += 1;
        if f1.abs() < best_f.abs() {
            best_x = x1;
            best_y = y1;
            best_f = f1;
        }

        // Maintain bracket if we ever see a sign change (guarantees convergence on monotonic/continuous models)
        let mut bracket: Option<(f64, f64, f64, f64)> = if f0 * f1 < 0.0 {
            Some((x0, f0, x1, f1))
        } else {
            None
        };

        while iters < max_iters && best_f.abs() > tolerance {
            // Try secant step; fall back to bisection if bracketed and secant leaves bracket or stalls
            let secant_x = if (f1 - f0).abs() > 1e-15 {
                Some(x1 - f1 * (x1 - x0) / (f1 - f0))
            } else {
                None
            };

            let x_next = match (secant_x, bracket) {
                (Some(sx), Some((a, _, b, _))) if sx.is_finite() && sx > a.min(b) && sx < a.max(b) => sx,
                (_, Some((a, _, b, _))) => 0.5 * (a + b),
                (Some(sx), None) if sx.is_finite() => {
                    // Clamp giant jumps during unbracketed search
                    let max_jump = (x1 - x0).abs().max(1.0) * 10.0;
                    x1 + (sx - x1).clamp(-max_jump, max_jump)
                }
                _ => x1 + step * (iters as f64),
            };

            let (y_next, f_next) = eval_residual(x_next)?;
            iters += 1;

            if f_next.abs() < best_f.abs() {
                best_x = x_next;
                best_y = y_next;
                best_f = f_next;
            }

            if let Some((a, fa, b, fb)) = bracket {
                if fa * f_next <= 0.0 {
                    bracket = Some((a, fa, x_next, f_next));
                } else {
                    bracket = Some((x_next, f_next, b, fb));
                }
            } else if f1 * f_next < 0.0 {
                bracket = Some((x1, f1, x_next, f_next));
            } else if f0 * f_next < 0.0 {
                bracket = Some((x0, f0, x_next, f_next));
            }

            x0 = x1;
            y0 = y1;
            f0 = f1;
            x1 = x_next;
            y1 = y_next;
            f1 = f_next;
            let _ = y0;
        }
    }

    let converged = best_f.abs() <= tolerance;
    let applied_output_path = if let Some(out) = apply_output {
        if !converged {
            bail!(
                "goalseek did not converge (residual {best_f:.4e} > tolerance {tolerance:.4e}); refusing to write unconverged value to '{}'",
                out.display()
            );
        }
        // H8 FIX: Solve runs on a detached read-only workbook; persist cleanly through the
        // full preserving `patch_file_with_options` path against the original workbook!
        drop(wb);
        let edit_spec = format!("{vary_label}={best_x}");
        let in_place = out == path;
        patch_file_with_options(
            path,
            &[edit_spec],
            if in_place { None } else { Some(out) },
            in_place,
            false,
            false,
        )?;
        Some(out.display().to_string())
    } else {
        None
    };

    Ok(GoalSeekReport {
        path: path.display().to_string(),
        vary_cell: vary_label,
        target_cell: target_label,
        target_value: target_val,
        initial_input,
        solved_input: best_x,
        achieved_output: best_y,
        residual: best_f,
        converged,
        iterations: iters,
        elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
        applied_output_path,
    })
}

#[derive(Debug, Clone, Deserialize)]
pub struct ScenarioEntry {
    pub name: String,
    /// Map of "Sheet!A1" (or "A1") -> numeric, boolean, string, or null (clear)
    #[serde(default)]
    pub inputs: BTreeMap<String, serde_json::Value>,
}

#[derive(Debug, Clone, Deserialize)]
pub struct ScenarioSpec {
    /// Output cell addresses to record for every scenario (e.g. ["Model!F2", "Model!F5", "Model!F7"])
    pub outputs: Vec<String>,
    /// Optional human-readable column labels for outputs (e.g. {"Model!F2": "FY Revenue"})
    #[serde(default)]
    pub output_labels: BTreeMap<String, String>,
    /// Arbitrary list of named multi-input scenarios
    pub scenarios: Vec<ScenarioEntry>,
    /// Include an unedited "Baseline" row automatically (default: true)
    #[serde(default = "default_true")]
    pub include_baseline: bool,
}

fn default_true() -> bool {
    true
}

#[derive(Debug, Clone, Serialize)]
pub struct ScenarioResultRow {
    pub name: String,
    pub inputs_applied: usize,
    /// Output address -> formatted string (using workbook number format)
    pub formatted_outputs: BTreeMap<String, String>,
    /// Output address -> raw numeric or string value
    pub raw_outputs: BTreeMap<String, serde_json::Value>,
}

#[derive(Debug, Clone, Serialize)]
pub struct ScenariosReport {
    pub path: String,
    pub outputs: Vec<String>,
    pub scenarios_evaluated: usize,
    pub elapsed_ms: f64,
    pub results: Vec<ScenarioResultRow>,
    pub table: Vec<Vec<String>>,
}

/// Evaluate arbitrary named combinations of multi-cell/multi-sheet inputs with multiple recorded
/// outputs in a single in-memory session (reusing workbook styles for formatted output values).
pub fn scenarios_file(path: &Path, spec: &ScenarioSpec) -> Result<ScenariosReport> {
    let t0 = Instant::now();
    if !is_xlsx_family(path) {
        bail!("scenarios requires an .xlsx/.xlsm file");
    }
    if spec.outputs.is_empty() {
        bail!("scenarios requires at least one output cell");
    }
    if spec.scenarios.is_empty() && !spec.include_baseline {
        bail!("scenarios requires at least one scenario");
    }

    let bytes = std::fs::read(path)
        .with_context(|| format!("failed to read '{}'", path.display()))?;
    let style_reg = StyleRegistry::from_xlsx_bytes(&bytes);

    let (mut wb, preflight, _) = open_preserving_with_preflight(
        &bytes,
        "failed to open workbook",
        is_lenient_mode(),
        true,
    )?;
    let xml_meta = parse_all_sheets_xml_meta(&preflight.normalized_bytes).unwrap_or_default();
    let default_sheet = wb
        .sheet_names()
        .into_iter()
        .next()
        .ok_or_else(|| anyhow::anyhow!("workbook has no sheets"))?;

    // Resolve output refs once
    let mut resolved_outputs: Vec<(String, String, u32, u32, Option<usize>)> = Vec::new();
    for out_str in &spec.outputs {
        let cref = parse_cell_ref(out_str)?;
        let sheet = cref.sheet.unwrap_or_else(|| default_sheet.clone());
        let style_idx = xml_meta
            .get(&sheet)
            .and_then(|sm| sm.cells.get(&(cref.row, cref.col)))
            .and_then(|cm| cm.style_idx);
        resolved_outputs.push((out_str.clone(), sheet, cref.row, cref.col, style_idx));
    }

    // Collect every input coordinate touched across ALL scenarios so we can snapshot & restore cleanly
    let mut touched_inputs: BTreeSet<(String, u32, u32)> = BTreeSet::new();
    let mut parsed_scenarios: Vec<(String, Vec<(String, u32, u32, LiteralValue)>)> = Vec::new();

    for sc in &spec.scenarios {
        let mut overrides = Vec::with_capacity(sc.inputs.len());
        for (addr, jval) in &sc.inputs {
            let cref = parse_cell_ref(addr)?;
            let sheet = cref.sheet.unwrap_or_else(|| default_sheet.clone());
            touched_inputs.insert((sheet.clone(), cref.row, cref.col));
            let lit = json_to_literal(jval);
            overrides.push((sheet, cref.row, cref.col, lit));
        }
        parsed_scenarios.push((sc.name.clone(), overrides));
    }

    // M3 FIX: Detect whether ANY scenario overrides a formula cell; if so, evaluate each scenario
    // on a fresh detached workbook instance so scenario order can NEVER leak destroyed formulas!
    let any_input_is_formula = touched_inputs
        .iter()
        .any(|(sheet, r, c)| wb.get_formula(sheet, *r, *c).is_some());

    // Baseline evaluate + snapshot original values of every touched input cell
    wb.evaluate_all()
        .map_err(|e| anyhow::anyhow!("baseline evaluation failed: {e}"))?;
    let mut baseline_inputs: BTreeMap<(String, u32, u32), LiteralValue> = BTreeMap::new();
    for (sheet, r, c) in &touched_inputs {
        let orig = wb.get_value(sheet, *r, *c).unwrap_or(LiteralValue::Empty);
        baseline_inputs.insert((sheet.clone(), *r, *c), orig);
    }

    let read_outputs = |wb: &Workbook| -> (BTreeMap<String, String>, BTreeMap<String, serde_json::Value>) {
        let mut formatted = BTreeMap::new();
        let mut raw = BTreeMap::new();
        for (label, sheet, r, c, style_idx) in &resolved_outputs {
            let v = wb.get_value(sheet, *r, *c);
            let (fmt_s, jv) = match v {
                Some(LiteralValue::Number(n)) => (
                    style_reg.format_number_for_style(n, *style_idx),
                    serde_json::json!(n),
                ),
                Some(LiteralValue::Int(i)) => (
                    style_reg.format_number_for_style(i as f64, *style_idx),
                    serde_json::json!(i),
                ),
                Some(LiteralValue::Boolean(b)) => (
                    if b { "TRUE" } else { "FALSE" }.to_string(),
                    serde_json::json!(b),
                ),
                Some(LiteralValue::Text(s)) => (s.clone(), serde_json::json!(s)),
                Some(LiteralValue::Error(e)) => {
                    let s = e.to_string();
                    (s.clone(), serde_json::json!(s))
                }
                Some(other) => {
                    let s = format_literal(&other);
                    (s.clone(), serde_json::json!(s))
                }
                None => (String::new(), serde_json::Value::Null),
            };
            formatted.insert(label.clone(), fmt_s);
            raw.insert(label.clone(), jv);
        }
        (formatted, raw)
    };

    let mut results = Vec::new();
    if spec.include_baseline {
        let (fmt_out, raw_out) = read_outputs(&wb);
        results.push(ScenarioResultRow {
            name: "Baseline".to_string(),
            inputs_applied: 0,
            formatted_outputs: fmt_out,
            raw_outputs: raw_out,
        });
    }

    for (sc_name, overrides) in &parsed_scenarios {
        if any_input_is_formula {
            let mut sc_wb = Workbook::open_preserving(
                preflight.normalized_bytes.clone(),
                workbook_recalc_options(),
            )
            .map_err(|e| explain_recalc_err("failed to open workbook for scenario", e))?;
            sc_wb.detach_preserving();
            for (sheet, r, c, lit) in overrides {
                sc_wb
                    .set_value(sheet, *r, *c, lit.clone())
                    .map_err(|e| anyhow::anyhow!("apply scenario '{sc_name}' {sheet}!{}: {e}", format_a1(*r, *c)))?;
            }
            sc_wb
                .evaluate_all()
                .map_err(|e| anyhow::anyhow!("evaluation failed in scenario '{sc_name}': {e}"))?;
            let (fmt_out, raw_out) = read_outputs(&sc_wb);
            results.push(ScenarioResultRow {
                name: sc_name.clone(),
                inputs_applied: overrides.len(),
                formatted_outputs: fmt_out,
                raw_outputs: raw_out,
            });
        } else {
            // Fast incremental reset when all touched inputs are plain value cells
            for ((sheet, r, c), orig) in &baseline_inputs {
                wb.set_value(sheet, *r, *c, orig.clone())
                    .map_err(|e| anyhow::anyhow!("reset baseline {sheet}!{}: {e}", format_a1(*r, *c)))?;
            }
            for (sheet, r, c, lit) in overrides {
                wb.set_value(sheet, *r, *c, lit.clone())
                    .map_err(|e| anyhow::anyhow!("apply scenario '{sc_name}' {sheet}!{}: {e}", format_a1(*r, *c)))?;
            }
            wb.evaluate_all()
                .map_err(|e| anyhow::anyhow!("evaluation failed in scenario '{sc_name}': {e}"))?;
            let (fmt_out, raw_out) = read_outputs(&wb);
            results.push(ScenarioResultRow {
                name: sc_name.clone(),
                inputs_applied: overrides.len(),
                formatted_outputs: fmt_out,
                raw_outputs: raw_out,
            });
        }
    }

    // Build clean Markdown table
    let mut header = vec!["Scenario".to_string()];
    for out_addr in &spec.outputs {
        let col_name = spec
            .output_labels
            .get(out_addr)
            .cloned()
            .unwrap_or_else(|| out_addr.clone());
        header.push(col_name);
    }
    let mut table = vec![header];
    for row in &results {
        let mut line = vec![row.name.clone()];
        for out_addr in &spec.outputs {
            line.push(
                row.formatted_outputs
                    .get(out_addr)
                    .cloned()
                    .unwrap_or_default(),
            );
        }
        table.push(line);
    }

    Ok(ScenariosReport {
        path: path.display().to_string(),
        outputs: spec.outputs.clone(),
        scenarios_evaluated: results.len(),
        elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
        results,
        table,
    })
}

fn json_to_literal(v: &serde_json::Value) -> LiteralValue {
    match v {
        serde_json::Value::Null => LiteralValue::Empty,
        serde_json::Value::Bool(b) => LiteralValue::Boolean(*b),
        serde_json::Value::Number(n) => {
            if let Some(f) = n.as_f64() {
                LiteralValue::Number(f)
            } else {
                LiteralValue::Text(n.to_string())
            }
        }
        serde_json::Value::String(s) => LiteralValue::Text(s.clone()),
        other => LiteralValue::Text(other.to_string()),
    }
}
