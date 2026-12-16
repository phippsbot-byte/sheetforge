mod address;
mod engine;
mod engine_ext;
mod format;
mod mcp;
mod ooxml_sanitize;
mod render;
mod structural;
mod style_writer;
mod theme;
mod trace;
mod xml_patch;

use std::collections::BTreeMap;
use std::path::PathBuf;

use anyhow::Result;
use clap::{Parser, Subcommand};

use crate::address::parse_a1_coords;
use crate::engine::{
    CreateSpec, ScenarioSpec, audit_file, audit_highlights_for_file, convert_file,
    create_from_spec, diff_files, format_markdown_table, goalseek_file, inspect_file,
    load_edits_file, patch_file_with_options, read_range, recalc_file,
    render_all_sheets_pdf_with_prefs, render_file_with_highlights, render_file_with_prefs,
    scenarios_file, set_lenient_mode, set_max_formulas_limit, set_max_work_limit, verify_file,
    whatif_file,
};
use crate::render::{CellHighlight, RenderPrefs};
use crate::structural::{StructuralOp, StructuralReport, apply_structural_op};
use crate::trace::{TraceDirection, format_trace_tree, trace_cell};

#[derive(Parser)]
#[command(
    name = "sheetforge",
    version,
    about = "Lossless, zero-LibreOffice spreadsheet engine, CLI, and MCP server for AI agents"
)]
struct Cli {
    /// Emit machine-readable JSON output
    #[arg(long, global = true)]
    json: bool,

    /// Override maximum formula cell limit (default 2,000,000; or env SHEETFORGE_MAX_FORMULAS)
    #[arg(long, global = true)]
    max_formulas: Option<usize>,

    /// Override maximum affected-dependency work-unit limit (default 2,000,000,000; or env SHEETFORGE_MAX_WORK)
    #[arg(long, global = true)]
    max_work: Option<u64>,

    /// Lenient mode for malformed workbooks: keep last occurrence of duplicate rows and preserve cached values on unparseable formulas (or env SHEETFORGE_LENIENT=1)
    #[arg(long, global = true)]
    lenient: bool,

    #[command(subcommand)]
    command: Commands,
}

#[derive(Subcommand)]
enum Commands {
    /// Compact structural overview of any .xlsx/.xlsm/.xls/.xlsb/.ods workbook
    Inspect { file: PathBuf },

    /// Read a sheet or A1 range (e.g. Model!A1:F20)
    Read {
        file: PathBuf,
        range: Option<String>,
        /// Also include cell formulas
        #[arg(long)]
        formulas: bool,
        /// Output format: md, csv, or json
        #[arg(long, default_value = "md")]
        format: String,
    },

    /// Losslessly patch values and/or formulas, recalculate, and print blast-radius diff + preservation receipt
    Patch {
        file: PathBuf,
        /// Cell edit in the form Sheet!A1=value, Sheet!A1==SUM(B1:B5), or Sheet!A1=clear
        #[arg(long = "set")]
        edits: Vec<String>,
        /// Optional JSON file of edits (array of 'Sheet!A1=val' strings or {"Sheet!A1": val} object)
        #[arg(long)]
        edits_file: Option<PathBuf>,
        /// Destination file path (default: <stem>.patched.xlsx)
        #[arg(short, long)]
        output: Option<PathBuf>,
        /// Overwrite input file atomically
        #[arg(long)]
        in_place: bool,
        /// Compute full blast-radius diff without writing to disk
        #[arg(long)]
        dry_run: bool,
        /// Surgical OOXML patch-only mode without running the calculation engine (sets fullCalcOnLoad=1 for Excel)
        #[arg(long)]
        no_recalc: bool,
        /// Take a highlighted visual verification photo (.png) of the patched workbook (green=edited, yellow=recalculated)
        #[arg(long)]
        photo: Option<PathBuf>,
        /// Optional sheet or range for --photo (default: sheet with most changes)
        #[arg(long)]
        photo_range: Option<String>,
    },

    /// Losslessly insert rows and shift all coordinates + formulas across every sheet
    InsertRows {
        file: PathBuf,
        #[arg(long)]
        sheet: String,
        /// 1-based row index to insert before
        #[arg(long)]
        at: u32,
        #[arg(long, default_value_t = 1)]
        count: u32,
        #[arg(short, long)]
        output: Option<PathBuf>,
        #[arg(long)]
        in_place: bool,
    },

    /// Losslessly delete rows and shift/invalidate formulas across every sheet
    DeleteRows {
        file: PathBuf,
        #[arg(long)]
        sheet: String,
        /// 1-based starting row index to delete
        #[arg(long)]
        at: u32,
        #[arg(long, default_value_t = 1)]
        count: u32,
        #[arg(short, long)]
        output: Option<PathBuf>,
        #[arg(long)]
        in_place: bool,
    },

    /// Losslessly insert columns and shift all coordinates + formulas across every sheet
    InsertCols {
        file: PathBuf,
        #[arg(long)]
        sheet: String,
        /// 1-based column index (or letter like C) to insert before
        #[arg(long)]
        at: String,
        #[arg(long, default_value_t = 1)]
        count: u32,
        #[arg(short, long)]
        output: Option<PathBuf>,
        #[arg(long)]
        in_place: bool,
    },

    /// Losslessly delete columns and shift/invalidate formulas across every sheet
    DeleteCols {
        file: PathBuf,
        #[arg(long)]
        sheet: String,
        /// 1-based column index (or letter like C) to delete
        #[arg(long)]
        at: String,
        #[arg(long, default_value_t = 1)]
        count: u32,
        #[arg(short, long)]
        output: Option<PathBuf>,
        #[arg(long)]
        in_place: bool,
    },

    /// Losslessly recalculate all formulas and write fresh cached values to disk
    Recalc {
        file: PathBuf,
        #[arg(short, long)]
        output: Option<PathBuf>,
        #[arg(long)]
        in_place: bool,
    },

    /// Audit a workbook for formula errors, stale caches, hardcoded overrides, and ### overflow risks
    Audit { file: PathBuf },

    /// Verify Sheetforge recalculation parity against Excel's existing cached values (SAFE / CAUTION / USE_NO_RECALC)
    Verify {
        file: PathBuf,
        /// Numeric tolerance for absolute or relative match (default 1e-6)
        #[arg(long, default_value_t = 1e-6)]
        tol: f64,
        /// Maximum number of worst mismatches to display (default 25)
        #[arg(long, default_value_t = 25)]
        limit: usize,
    },

    /// Semantic cell-by-cell diff of values and formulas between two workbooks
    Diff {
        file_a: PathBuf,
        file_b: PathBuf,
        /// Optional highlighted visual diff photo (.png) showing changed cells on file_b
        #[arg(long)]
        photo: Option<PathBuf>,
        /// Optional sheet or range for --photo
        #[arg(long)]
        photo_range: Option<String>,
    },

    /// Take a crisp 2x PNG photo of a sheet/range for visual inspection (zero LibreOffice)
    #[command(alias = "screenshot")]
    Photo {
        file: PathBuf,
        /// Optional sheet or A1 range (e.g. Model!A1:F20). Defaults to first sheet's active range.
        range: Option<String>,
        /// Output PNG path (default: <stem>.photo.png, or directory when --all-sheets is set)
        #[arg(short, long)]
        output: Option<PathBuf>,
        /// Capture one PNG photo per sheet in the workbook
        #[arg(long)]
        all_sheets: bool,
        /// Display formulas instead of calculated values
        #[arg(long)]
        show_formulas: bool,
        /// Overlay audit findings directly onto cells (orange=hardcoded override, purple=engine compat warning, blue=stale cache, red=error)
        #[arg(long)]
        audit: bool,
        /// Chrome theme: navy, slate, emerald, crimson, modern, light, dark (env: SHEETFORGE_THEME)
        #[arg(long)]
        theme: Option<String>,
        /// Preferred font family (e.g. "Aptos", "Calibri", "Helvetica Neue", "Arial") (env: SHEETFORGE_FONT)
        #[arg(long)]
        font: Option<String>,
        /// Preferred base font size in px (default 11.5) (env: SHEETFORGE_FONT_SIZE)
        #[arg(long)]
        font_size: Option<f64>,
    },

    /// Render a sheet or range to a crisp 2x PNG, vector PDF, or SVG (use --all with .pdf for a multi-sheet board pack)
    Render {
        file: PathBuf,
        range: Option<String>,
        #[arg(short, long)]
        output: PathBuf,
        /// Render all non-empty sheets into a single multi-page vector PDF pack
        #[arg(long, alias = "all-sheets")]
        all: bool,
        /// Display formulas instead of calculated values
        #[arg(long)]
        show_formulas: bool,
        /// Overlay audit findings directly onto cells
        #[arg(long)]
        audit: bool,
        /// Chrome theme: navy, slate, emerald, crimson, modern, light, dark, or path to .thmx
        #[arg(long)]
        theme: Option<String>,
        /// Preferred font family (e.g. "Aptos", "Calibri", "Helvetica Neue", "Arial")
        #[arg(long)]
        font: Option<String>,
        /// Preferred base font size in px (default 11.5)
        #[arg(long)]
        font_size: Option<f64>,
    },

    /// Trace formula precedents (upstream inputs) and/or dependents (downstream impact) across all sheets
    Trace {
        file: PathBuf,
        /// Target cell, e.g. Model!F5 or 'DCF'!C24
        cell: String,
        /// Trace direction: precedents, dependents, or both
        #[arg(long, default_value = "both")]
        direction: String,
        /// Maximum traversal depth (1..12, default 6)
        #[arg(long, default_value_t = 6)]
        depth: usize,
    },

    /// Run an in-memory 1D or 2D sensitivity / what-if matrix across live formulas
    Whatif {
        file: PathBuf,
        /// Primary sweep, e.g. Assumptions!B2=1000000,1400000,1800000
        #[arg(long)]
        input: String,
        /// Optional second sweep for a 2D sensitivity grid, e.g. Assumptions!B3=0.15,0.22,0.30
        #[arg(long)]
        input2: Option<String>,
        /// Output cell(s) to record, e.g. --output Model!F5
        #[arg(short, long = "output", required = true)]
        outputs: Vec<String>,
    },

    /// Numerically solve for the input value that makes a target formula equal a desired value
    Goalseek {
        file: PathBuf,
        /// Target constraint, e.g. Model!F5=0
        #[arg(long)]
        target: String,
        /// Input cell to vary, e.g. Assumptions!B2
        #[arg(long)]
        vary: String,
        /// Convergence tolerance (default 1e-6)
        #[arg(long, default_value_t = 1e-6)]
        tolerance: f64,
        /// Optional output path to write a losslessly patched workbook with the solved input
        #[arg(short, long)]
        apply: Option<PathBuf>,
    },

    /// Run batch named scenarios with arbitrary multi-cell/multi-sheet inputs and multiple outputs
    Scenarios {
        file: PathBuf,
        /// JSON spec file with {"outputs": [...], "output_labels": {...}, "scenarios": [{"name": "...", "inputs": {...}}]}
        #[arg(long)]
        spec: PathBuf,
    },

    /// Convert .xls/.xlsb/.ods/.xlsx to .xlsx (recalculated), .csv, .json, or .md
    Convert {
        input: PathBuf,
        #[arg(short, long)]
        output: PathBuf,
        #[arg(long)]
        sheet: Option<String>,
    },

    /// Create a freshly calculated .xlsx from a JSON spec file
    Create {
        spec: PathBuf,
        #[arg(short, long)]
        output: PathBuf,
        /// Override Excel theme (preset name OR path to any Office .thmx file)
        #[arg(long)]
        theme: Option<String>,
        /// Override workbook font family (e.g. "Calibri", "Aptos", "Georgia", "Arial")
        #[arg(long)]
        font: Option<String>,
        /// Override workbook base font size in Excel points (default 11.0)
        #[arg(long)]
        font_size: Option<f64>,
    },

    /// Losslessly apply an Excel theme (built-in preset or any Office .thmx file) to an existing workbook
    ApplyTheme {
        file: PathBuf,
        /// Theme name (navy/slate/emerald/crimson/monochrome/modern) or path to a .thmx file (defaults to saved config)
        #[arg(long)]
        theme: Option<String>,
        /// Destination .xlsx/.xlsm path
        #[arg(short, long)]
        output: Option<PathBuf>,
        /// Overwrite input file in place
        #[arg(long)]
        in_place: bool,
    },

    /// View or update persistent user preferences (~/.config/sheetforge/config.toml: default .thmx theme, font, size)
    Config {
        /// Set default Excel theme (built-in name or path to a .thmx file; .thmx files are copied into ~/.config/sheetforge/)
        #[arg(long)]
        set_theme: Option<String>,
        /// Set default preferred font family
        #[arg(long)]
        set_font: Option<String>,
        /// Set default preferred base font size (points/px)
        #[arg(long)]
        set_font_size: Option<f64>,
        /// Reset saved preferences back to defaults
        #[arg(long)]
        reset: bool,
    },

    /// Print a compact agent-friendly cheat sheet and MCP config snippet
    AgentGuide,

    /// Start stdio MCP server for AI agents (Claude Code, Codex, Cursor, Hermes)
    Mcp,
}

fn main() -> Result<()> {
    let cli = Cli::parse();
    if let Some(limit) = cli.max_formulas {
        set_max_formulas_limit(limit);
    }
    if let Some(work) = cli.max_work {
        set_max_work_limit(work);
    }
    if cli.lenient {
        set_lenient_mode(true);
    }

    match cli.command {
        Commands::Inspect { file } => {
            let report = inspect_file(&file)?;
            if cli.json {
                println!("{}", serde_json::to_string_pretty(&report)?);
            } else {
                println!(
                    "{} ({}, {} bytes) — inspected in {:.1} ms",
                    report.path, report.format, report.size_bytes, report.elapsed_ms
                );
                println!("SHA-256: {}", report.sha256);
                if let Some(ref writer) = report.stored_by {
                    println!("Stored by: {writer}");
                }
                if let Some(pkg) = &report.package {
                    println!(
                        "Package: {} ZIP parts | charts: {} | pivots: {} | tables: {} | validations: {} | comments: {} | extLinks: {} | macros: {}",
                        pkg.total_parts,
                        pkg.charts,
                        pkg.pivots,
                        pkg.tables,
                        pkg.data_validations,
                        pkg.comments,
                        pkg.external_links,
                        if pkg.macros { "yes" } else { "no" }
                    );
                    if !pkg.hidden_sheets.is_empty() {
                        println!("Hidden sheets: {}", pkg.hidden_sheets.join(", "));
                    }
                    if !pkg.named_ranges.is_empty() {
                        let total_nr = pkg.named_ranges.len();
                        let hidden_nr = pkg.named_ranges.iter().filter(|n| n.hidden).count();
                        let shown = total_nr.min(12);
                        let preview: Vec<String> = pkg
                            .named_ranges
                            .iter()
                            .take(shown)
                            .map(|n| {
                                if n.hidden {
                                    format!("{} [hidden]={}", n.name, n.refers_to)
                                } else {
                                    format!("{}={}", n.name, n.refers_to)
                                }
                            })
                            .collect();
                        let mut meta = format!("{total_nr}");
                        if hidden_nr > 0 {
                            meta.push_str(&format!(", {hidden_nr} hidden"));
                        }
                        if shown < total_nr {
                            meta.push_str(&format!(", showing {shown} of {total_nr}"));
                        }
                        println!("Named ranges ({meta}): {}", preview.join(", "));
                    }
                    if let Some(cp) = &pkg.calc_props {
                        println!(
                            "CalcProps: mode={} | iterate={} | fullCalcOnLoad={}",
                            cp.calc_mode.as_deref().unwrap_or("auto"),
                            cp.iterate,
                            cp.full_calc_on_load
                        );
                    }
                }
                for s in &report.sheets {
                    println!(
                        "  - {} ({}x{}, {} cells, {} formulas, {} errors)",
                        s.name, s.rows, s.cols, s.non_empty_cells, s.formula_cells, s.error_cells
                    );
                    if !s.header_preview.is_empty() {
                        println!("    headers: {}", s.header_preview.join(" | "));
                    }
                }
                if !report.auto_heals.is_empty() {
                    println!("Auto-normalized OOXML quirks ({}):", report.auto_heals.len());
                    for h in &report.auto_heals {
                        println!("  [AUTO-HEAL] {} ({}): {}", h.sheet, h.kind, h.detail);
                    }
                }
                if !report.preflight_defects.is_empty() {
                    println!("OOXML / formula defects ({}):", report.preflight_defects.len());
                    for d in &report.preflight_defects {
                        let off = d
                            .char_offset
                            .map(|o| format!(" [char offset {o}]"))
                            .unwrap_or_default();
                        println!(
                            "  [{}] {} {} ({} occurrence(s)): {}{}",
                            d.severity.to_uppercase(),
                            d.sheet,
                            d.location,
                            d.count,
                            d.message,
                            off
                        );
                        if let Some(ref f) = d.formula {
                            println!("    formula: \"{f}\"");
                        }
                        if let Some(ref sug) = d.suggestion {
                            println!("    fix: {sug}");
                        }
                    }
                }
            }
        }
        Commands::Read {
            file,
            range,
            formulas,
            format,
        } => {
            let res = read_range(&file, range.as_deref(), formulas)?;
            if cli.json || format == "json" {
                println!("{}", serde_json::to_string_pretty(&res)?);
            } else if format == "csv" {
                for row in &res.rows {
                    let line: Vec<String> = row
                        .iter()
                        .map(|v| {
                            if v.contains(',') || v.contains('"') || v.contains('\n') {
                                format!("\"{}\"", v.replace('"', "\"\""))
                            } else {
                                v.clone()
                            }
                        })
                        .collect();
                    println!("{}", line.join(","));
                }
            } else {
                println!("### {}\n", res.range);
                if formulas && let Some(ref fgrid) = res.formulas {
                    let merged: Vec<Vec<String>> = res
                        .rows
                        .iter()
                        .zip(fgrid.iter())
                        .map(|(vr, fr)| {
                            vr.iter()
                                .zip(fr.iter())
                                .map(|(v, f)| match f {
                                    Some(expr) => format!("{v} `{expr}`"),
                                    None => v.clone(),
                                })
                                .collect()
                        })
                        .collect();
                    print!("{}", format_markdown_table(&merged));
                } else {
                    print!("{}", format_markdown_table(&res.rows));
                }
            }
        }
        Commands::Patch {
            file,
            mut edits,
            edits_file,
            output,
            in_place,
            dry_run,
            no_recalc,
            photo,
            photo_range,
        } => {
            if let Some(ref ef) = edits_file {
                let mut from_file = load_edits_file(ef)?;
                edits.append(&mut from_file);
            }
            let report = patch_file_with_options(
                &file,
                &edits,
                output.as_deref(),
                in_place,
                dry_run,
                no_recalc,
            )?;
            let mut photo_report = None;
            if let Some(ref photo_path) = photo
                && let Some(ref saved_out) = report.output_path
            {
                let mut highlights = BTreeMap::new();
                let mut sheet_counts: BTreeMap<String, usize> = BTreeMap::new();
                for d in &report.deltas {
                    if let Ok((r, c)) = parse_a1_coords(&d.cell) {
                        highlights.insert(
                            (d.sheet.clone(), r, c),
                            if d.is_input {
                                CellHighlight::InputEdited
                            } else {
                                CellHighlight::RecalcChanged
                            },
                        );
                        *sheet_counts.entry(d.sheet.clone()).or_insert(0) += 1;
                    }
                }
                let auto_range = photo_range.clone().or_else(|| {
                    sheet_counts
                        .into_iter()
                        .max_by_key(|(_, n)| *n)
                        .map(|(s, _)| s)
                });
                let pr = render_file_with_highlights(
                    std::path::Path::new(saved_out),
                    auto_range.as_deref(),
                    photo_path,
                    false,
                    Some(&highlights),
                )?;
                photo_report = Some(pr);
            }
            if cli.json {
                let payload = if let Some(pr) = photo_report {
                    serde_json::json!({ "patch": report, "photo": pr })
                } else {
                    serde_json::to_value(&report)?
                };
                println!("{}", serde_json::to_string_pretty(&payload)?);
            } else {
                let mode = match (report.dry_run, report.recalculated) {
                    (true, true) => "DRY RUN",
                    (true, false) => "DRY RUN (NO-RECALC)",
                    (false, true) => "SAVED",
                    (false, false) => "SAVED (PATCH-ONLY / fullCalcOnLoad=1)",
                };
                println!(
                    "[{mode}] {} edit(s) ({} value, {} formula) -> {} cell(s) changed | {} formula caches updated in {:.1} ms",
                    report.edits_applied,
                    report.value_edits,
                    report.formula_edits,
                    report.deltas.len(),
                    report.cache_cells_changed,
                    report.elapsed_ms
                );
                if let Some(ref out) = report.output_path {
                    println!("Output: {out}");
                }
                if let Some(ref p) = report.preservation {
                    println!(
                        "Preservation receipt: {}/{} ZIP parts byte-identical (modified: {})",
                        p.identical_parts,
                        p.total_parts,
                        if p.modified_parts.is_empty() {
                            "none".to_string()
                        } else {
                            p.modified_parts.join(", ")
                        }
                    );
                }
                if !report.deltas.is_empty() {
                    println!("Blast radius:");
                    for d in &report.deltas {
                        let tag = if d.is_input { "INPUT " } else { "RECALC" };
                        let f_note = d
                            .formula
                            .as_deref()
                            .map(|f| format!("  [{f}]"))
                            .unwrap_or_default();
                        println!(
                            "  [{tag}] {}!{}: '{}' -> '{}'{}",
                            d.sheet, d.cell, d.before, d.after, f_note
                        );
                    }
                }
                if !report.new_errors.is_empty() {
                    println!("NEW ERRORS INTRODUCED:");
                    for e in &report.new_errors {
                        println!("  ! {e}");
                    }
                }
                if let Some(pr) = photo_report {
                    println!(
                        "Photo: {} ({}) [formulas: {}, errors: {}, overflow: {}] in {:.1} ms",
                        pr.output_path,
                        pr.range,
                        pr.formulas_shown,
                        pr.errors_shown,
                        pr.overflow_risks_shown,
                        pr.elapsed_ms
                    );
                }
            }
        }
        Commands::InsertRows {
            file,
            sheet,
            at,
            count,
            output,
            in_place,
        } => {
            let report = apply_structural_op(
                &file,
                &sheet,
                StructuralOp::InsertRows { at, count },
                output.as_deref(),
                in_place,
            )?;
            print_structural_report(&report, cli.json)?;
        }
        Commands::DeleteRows {
            file,
            sheet,
            at,
            count,
            output,
            in_place,
        } => {
            let report = apply_structural_op(
                &file,
                &sheet,
                StructuralOp::DeleteRows { at, count },
                output.as_deref(),
                in_place,
            )?;
            print_structural_report(&report, cli.json)?;
        }
        Commands::InsertCols {
            file,
            sheet,
            at,
            count,
            output,
            in_place,
        } => {
            let col = parse_col_arg(&at)?;
            let report = apply_structural_op(
                &file,
                &sheet,
                StructuralOp::InsertCols { at: col, count },
                output.as_deref(),
                in_place,
            )?;
            print_structural_report(&report, cli.json)?;
        }
        Commands::DeleteCols {
            file,
            sheet,
            at,
            count,
            output,
            in_place,
        } => {
            let col = parse_col_arg(&at)?;
            let report = apply_structural_op(
                &file,
                &sheet,
                StructuralOp::DeleteCols { at: col, count },
                output.as_deref(),
                in_place,
            )?;
            print_structural_report(&report, cli.json)?;
        }
        Commands::Recalc {
            file,
            output,
            in_place,
        } => {
            let report = recalc_file(&file, output.as_deref(), in_place)?;
            if cli.json {
                println!("{}", serde_json::to_string_pretty(&report)?);
            } else {
                println!(
                    "Recalculated {} formula(s) ({} cache(s) updated) in {:.1} ms -> {}",
                    report.formula_cells,
                    report.cache_cells_changed,
                    report.elapsed_ms,
                    report.output_path
                );
                println!(
                    "Phases: preflight {:.1} ms | graph build {:.1} ms | first eval {:.1} ms | serialize {:.1} ms",
                    report.timings.preflight_ms,
                    report.timings.graph_build_ms,
                    report.timings.first_eval_ms,
                    report.timings.serialize_ms
                );
                for h in &report.auto_heals {
                    println!("Auto-healed [{}] {}: {}", h.kind, h.sheet, h.detail);
                }
                for d in &report.lenient_defects_bypassed {
                    println!(
                        "Lenient bypass [{}] {} {} ({} occurrence(s)): {}",
                        d.kind, d.sheet, d.location, d.count, d.message
                    );
                }
                println!(
                    "Preservation receipt: {}/{} ZIP parts byte-identical",
                    report.preservation.identical_parts, report.preservation.total_parts
                );
            }
        }
        Commands::Audit { file } => {
            let report = audit_file(&file)?;
            if cli.json {
                println!("{}", serde_json::to_string_pretty(&report)?);
            } else {
                let status = if report.healthy { "HEALTHY" } else { "ISSUES FOUND" };
                println!(
                    "[{status}] {} — {} formulas audited in {:.1} ms (errors: {}, stale caches: {}, hardcoded overrides: {}, overflow risks: {})",
                    report.path,
                    report.total_formulas,
                    report.elapsed_ms,
                    report.error_count,
                    report.stale_cache_count,
                    report.hardcoded_override_count,
                    report.overflow_risk_count
                );
                for issue in &report.issues {
                    println!(
                        "  [{}] {}!{} ({}): {}",
                        issue.severity.to_uppercase(),
                        issue.sheet,
                        issue.cell,
                        issue.kind,
                        issue.message
                    );
                }
            }
            if report.error_count > 0 {
                std::process::exit(1);
            }
        }
        Commands::Verify { file, tol, limit } => {
            let report = verify_file(&file, tol, limit)?;
            if cli.json {
                println!("{}", serde_json::to_string_pretty(&report)?);
            } else {
                println!(
                    "Verify {} -> {} in {:.1} ms",
                    report.path, report.verdict, report.elapsed_ms
                );
                if let Some(ref writer) = report.stored_by {
                    println!("  Stored by: {writer}");
                }
                println!(
                    "  Phases: preflight {:.1} ms | xml meta {:.1} ms | graph build {:.1} ms | first eval {:.1} ms | cache compare {:.1} ms",
                    report.timings.preflight_ms,
                    report.timings.xml_meta_ms,
                    report.timings.graph_build_ms,
                    report.timings.first_eval_ms,
                    report.timings.cache_compare_ms
                );
                println!(
                    "  Formulas: {} total | {} compared | {} exact | {} within tol ({:.1e}) | {} mismatches | {} uncached | {} excluded (unparseable)",
                    report.total_formulas,
                    report.compared_formulas,
                    report.exact_matches,
                    report.within_tolerance,
                    report.tolerance,
                    report.mismatches,
                    report.uncached_formulas,
                    report.excluded_unparseable_formulas
                );
                println!(
                    "  Max delta: abs={:.4e} | rel={:.4e} (for |val| >= {:.1e})",
                    report.max_abs_diff, report.max_rel_diff, report.rel_diff_floor
                );
                println!("  Verdict: {}", report.recommendation);
                for h in &report.auto_heals {
                    println!("  [AUTO-HEAL] {} ({}): {}", h.sheet, h.kind, h.detail);
                }
                for m in &report.top_mismatches {
                    let delta = match (m.abs_diff, m.rel_diff) {
                        (Some(a), Some(r)) => format!(" (abs={a:.4e}, rel={r:.4e})"),
                        (Some(a), None) => format!(" (abs={a:.4e})"),
                        _ => String::new(),
                    };
                    println!(
                        "  [{}] {}!{}: stored='{}' vs sheetforge='{}'{} | {}",
                        m.kind, m.sheet, m.cell, m.excel_cached, m.sheetforge_eval, delta, m.formula
                    );
                }
            }
        }
        Commands::Diff {
            file_a,
            file_b,
            photo,
            photo_range,
        } => {
            let report = diff_files(&file_a, &file_b)?;
            let mut photo_report = None;
            if let Some(ref photo_path) = photo {
                let mut highlights = BTreeMap::new();
                let mut sheet_counts: BTreeMap<String, usize> = BTreeMap::new();
                for d in &report.differences {
                    if let Ok((r, c)) = parse_a1_coords(&d.cell) {
                        highlights.insert(
                            (d.sheet.clone(), r, c),
                            if d.formula_b.is_some() {
                                CellHighlight::RecalcChanged
                            } else {
                                CellHighlight::InputEdited
                            },
                        );
                        *sheet_counts.entry(d.sheet.clone()).or_insert(0) += 1;
                    }
                }
                let auto_range = photo_range.clone().or_else(|| {
                    sheet_counts
                        .into_iter()
                        .max_by_key(|(_, n)| *n)
                        .map(|(s, _)| s)
                });
                let pr = render_file_with_highlights(
                    &file_b,
                    auto_range.as_deref(),
                    photo_path,
                    false,
                    Some(&highlights),
                )?;
                photo_report = Some(pr);
            }
            if cli.json {
                let payload = if let Some(pr) = photo_report {
                    serde_json::json!({ "diff": report, "photo": pr })
                } else {
                    serde_json::to_value(&report)?
                };
                println!("{}", serde_json::to_string_pretty(&payload)?);
            } else {
                println!(
                    "Diff {} vs {} — {} difference(s) in {:.1} ms",
                    report.file_a, report.file_b, report.total_differences, report.elapsed_ms
                );
                for d in &report.differences {
                    println!(
                        "  {}!{}: '{}' -> '{}' (formulas: {:?} -> {:?})",
                        d.sheet, d.cell, d.value_a, d.value_b, d.formula_a, d.formula_b
                    );
                }
                if let Some(pr) = photo_report {
                    println!(
                        "Diff photo: {} ({}) [formulas: {}, errors: {}, overflow: {}] in {:.1} ms",
                        pr.output_path,
                        pr.range,
                        pr.formulas_shown,
                        pr.errors_shown,
                        pr.overflow_risks_shown,
                        pr.elapsed_ms
                    );
                }
            }
        }
        Commands::Photo {
            file,
            range,
            output,
            all_sheets,
            show_formulas,
            audit,
            theme,
            font,
            font_size,
        } => {
            let prefs = resolve_render_prefs(theme, font, font_size);
            let audit_hl = if audit {
                Some(audit_highlights_for_file(&file)?)
            } else {
                None
            };
            let hl_ref = audit_hl.as_ref().map(|(m, _)| m);
            if all_sheets {
                let info = inspect_file(&file)?;
                let out_dir = output.unwrap_or_else(|| {
                    file.parent()
                        .map(|p| p.to_path_buf())
                        .unwrap_or_else(|| PathBuf::from("."))
                });
                std::fs::create_dir_all(&out_dir)?;
                let stem = file
                    .file_stem()
                    .and_then(|s| s.to_str())
                    .unwrap_or("workbook");
                let mut reports = Vec::new();
                for s in &info.sheets {
                    let safe_name: String = s
                        .name
                        .chars()
                        .map(|ch| if ch.is_alphanumeric() || ch == '-' || ch == '_' { ch } else { '_' })
                        .collect();
                    let dest = out_dir.join(format!("{stem}.{safe_name}.png"));
                    let r = render_file_with_prefs(&file, Some(&s.name), &dest, show_formulas, hl_ref, prefs.clone())?;
                    reports.push(r);
                }
                if cli.json {
                    println!("{}", serde_json::to_string_pretty(&reports)?);
                } else {
                    for r in &reports {
                        println!(
                            "Photo {} -> {} [formulas: {}, errors: {}, overflow: {}] in {:.1} ms",
                            r.range,
                            r.output_path,
                            r.formulas_shown,
                            r.errors_shown,
                            r.overflow_risks_shown,
                            r.elapsed_ms
                        );
                    }
                }
            } else {
                let dest = output.unwrap_or_else(|| {
                    let stem = file
                        .file_stem()
                        .and_then(|s| s.to_str())
                        .unwrap_or("workbook");
                    let parent = file.parent().unwrap_or_else(|| std::path::Path::new("."));
                    parent.join(format!("{stem}.photo.png"))
                });
                let report = render_file_with_prefs(&file, range.as_deref(), &dest, show_formulas, hl_ref, prefs)?;
                if cli.json {
                    println!("{}", serde_json::to_string_pretty(&report)?);
                } else {
                    println!(
                        "Photo {} -> {} [formulas: {}, errors: {}, overflow: {}] in {:.1} ms",
                        report.range,
                        report.output_path,
                        report.formulas_shown,
                        report.errors_shown,
                        report.overflow_risks_shown,
                        report.elapsed_ms
                    );
                }
            }
        }
        Commands::Render {
            file,
            range,
            output,
            all,
            show_formulas,
            audit,
            theme,
            font,
            font_size,
        } => {
            let prefs = resolve_render_prefs(theme, font, font_size);
            let audit_hl = if audit {
                Some(audit_highlights_for_file(&file)?)
            } else {
                None
            };
            let hl_ref = audit_hl.as_ref().map(|(m, _)| m);
            let report = if all {
                render_all_sheets_pdf_with_prefs(&file, &output, show_formulas, hl_ref, prefs)?
            } else {
                render_file_with_prefs(&file, range.as_deref(), &output, show_formulas, hl_ref, prefs)?
            };
            if cli.json {
                println!("{}", serde_json::to_string_pretty(&report)?);
            } else {
                println!(
                    "Rendered {} -> {} ({}) [formulas: {}, errors: {}, overflow: {}] in {:.1} ms",
                    report.range,
                    report.output_path,
                    report.format,
                    report.formulas_shown,
                    report.errors_shown,
                    report.overflow_risks_shown,
                    report.elapsed_ms
                );
            }
        }
        Commands::Trace {
            file,
            cell,
            direction,
            depth,
        } => {
            let dir = TraceDirection::parse(&direction)?;
            let report = trace_cell(&file, &cell, dir, depth)?;
            if cli.json {
                println!("{}", serde_json::to_string_pretty(&report)?);
            } else {
                println!(
                    "Trace {} = {} {} — {} precedent(s), {} dependent(s), {} root input(s) in {:.1} ms",
                    report.target,
                    report.value,
                    report.formula.as_deref().unwrap_or("[input]"),
                    report.total_precedents,
                    report.total_dependents,
                    report.root_inputs.len(),
                    report.elapsed_ms
                );
                if let Some(ref prec) = report.precedents {
                    println!("\nPrecedents (upstream):");
                    let mut s = String::new();
                    format_trace_tree(prec, 0, &mut s);
                    print!("{s}");
                }
                if !report.root_inputs.is_empty() {
                    println!("\nRoot Hardcoded Inputs ({}):", report.root_inputs.len());
                    for ri in &report.root_inputs {
                        let lbl = ri
                            .label_hint
                            .as_deref()
                            .map(|l| format!("  ({l})"))
                            .unwrap_or_default();
                        println!("  {} = {}{lbl}", ri.address, ri.value);
                    }
                }
                if let Some(ref dep) = report.dependents {
                    println!("\nDependents (downstream):");
                    let mut s = String::new();
                    format_trace_tree(dep, 0, &mut s);
                    print!("{s}");
                }
            }
        }
        Commands::Whatif {
            file,
            input,
            input2,
            outputs,
        } => {
            let report = whatif_file(&file, &input, input2.as_deref(), &outputs)?;
            if cli.json {
                println!("{}", serde_json::to_string_pretty(&report)?);
            } else {
                println!(
                    "What-if ({}) — {} scenario(s) evaluated in {:.1} ms\n",
                    report.mode, report.scenarios_evaluated, report.elapsed_ms
                );
                print!("{}", format_markdown_table(&report.table));
            }
        }
        Commands::Goalseek {
            file,
            target,
            vary,
            tolerance,
            apply,
        } => {
            let report = goalseek_file(&file, &target, &vary, tolerance, 64, apply.as_deref())?;
            if cli.json {
                println!("{}", serde_json::to_string_pretty(&report)?);
            } else {
                let status = if report.converged {
                    "CONVERGED"
                } else {
                    "BEST EFFORT"
                };
                println!(
                    "[{status}] {} = {:.6} (was {:.6}) -> {} = {:.6} (target {:.6}, residual {:.2e}) in {} iters / {:.1} ms",
                    report.vary_cell,
                    report.solved_input,
                    report.initial_input,
                    report.target_cell,
                    report.achieved_output,
                    report.target_value,
                    report.residual,
                    report.iterations,
                    report.elapsed_ms
                );
                if let Some(ref out) = report.applied_output_path {
                    println!("Saved solved workbook losslessly to: {out}");
                }
            }
        }
        Commands::Scenarios { file, spec } => {
            let raw = std::fs::read_to_string(&spec)?;
            let parsed: ScenarioSpec = serde_json::from_str(&raw)?;
            let report = scenarios_file(&file, &parsed)?;
            if cli.json {
                println!("{}", serde_json::to_string_pretty(&report)?);
            } else {
                println!(
                    "Scenarios ({}) — {} scenario(s) x {} output(s) evaluated in {:.1} ms\n",
                    report.path,
                    report.scenarios_evaluated,
                    report.outputs.len(),
                    report.elapsed_ms
                );
                print!("{}", format_markdown_table(&report.table));
            }
        }
        Commands::Convert {
            input,
            output,
            sheet,
        } => {
            let report = convert_file(&input, &output, sheet.as_deref())?;
            if cli.json {
                println!("{}", serde_json::to_string_pretty(&report)?);
            } else {
                println!(
                    "Converted {} ({}) -> {} ({}) [{} sheet(s)] in {:.1} ms",
                    report.input_path,
                    report.input_format,
                    report.output_path,
                    report.output_format,
                    report.sheets_converted,
                    report.elapsed_ms
                );
            }
        }
        Commands::Create {
            spec,
            output,
            theme,
            font,
            font_size,
        } => {
            let raw = std::fs::read_to_string(&spec)?;
            let mut parsed: CreateSpec = serde_json::from_str(&raw)?;
            let (eff_theme, eff_font, eff_size) =
                crate::theme::effective_prefs(theme.or(parsed.theme.take()), font.or(parsed.font_name.take()), font_size.or(parsed.font_size.take()));
            parsed.theme = eff_theme;
            parsed.font_name = eff_font;
            parsed.font_size = eff_size;
            let report = create_from_spec(&parsed, &output)?;
            if cli.json {
                println!("{}", serde_json::to_string_pretty(&report)?);
            } else {
                println!(
                    "Created {} ({} sheet(s), {} formula(s) evaluated & cached) in {:.1} ms",
                    report.output_path,
                    report.sheets_created,
                    report.formulas_calculated,
                    report.elapsed_ms
                );
            }
        }
        Commands::ApplyTheme {
            file,
            theme,
            output,
            in_place,
        } => {
            let (eff_theme, _, _) = crate::theme::effective_prefs(theme, None, None);
            let bytes = std::fs::read(&file)?;
            let (out_bytes, theme_name) =
                crate::style_writer::apply_theme_to_existing_xlsx(&bytes, eff_theme.as_deref())?;
            let dest = if in_place {
                file.clone()
            } else {
                output.unwrap_or_else(|| {
                    let stem = file.file_stem().and_then(|s| s.to_str()).unwrap_or("workbook");
                    let ext = file.extension().and_then(|s| s.to_str()).unwrap_or("xlsx");
                    file.parent()
                        .unwrap_or_else(|| std::path::Path::new("."))
                        .join(format!("{stem}.themed.{ext}"))
                })
            };
            std::fs::write(&dest, &out_bytes)?;
            if cli.json {
                println!(
                    "{}",
                    serde_json::to_string_pretty(&serde_json::json!({
                        "input_path": file.display().to_string(),
                        "output_path": dest.display().to_string(),
                        "theme_applied": theme_name
                    }))?
                );
            } else {
                println!("Applied theme '{}' -> {}", theme_name, dest.display());
            }
        }
        Commands::Config {
            set_theme,
            set_font,
            set_font_size,
            reset,
        } => {
            if reset {
                if let Some(p) = crate::theme::config_path()
                    && p.exists()
                {
                    std::fs::remove_file(&p)?;
                }
                println!("Reset Sheetforge config to built-in defaults.");
            } else {
                let mut cfg = crate::theme::load_user_config();
                let mut changed = false;
                if let Some(t) = set_theme {
                    let p = std::path::PathBuf::from(&t);
                    if p.is_file() {
                        // Validate .thmx / .xml and copy into ~/.config/sheetforge/ so it stays durable
                        let loaded = crate::theme::load_theme_from_file(&p)?;
                        if let Some(dir) = crate::theme::config_dir() {
                            std::fs::create_dir_all(&dir)?;
                            let fname = p
                                .file_name()
                                .and_then(|s| s.to_str())
                                .unwrap_or("default.thmx");
                            let dest = dir.join(fname);
                            if dest != p {
                                std::fs::copy(&p, &dest)?;
                            }
                            cfg.theme = Some(dest.display().to_string());
                            println!(
                                "Installed theme '{}' (#{} / #{}, font: {}) -> {}",
                                loaded.name,
                                loaded.primary_dark,
                                loaded.primary_accent,
                                loaded.minor_font,
                                dest.display()
                            );
                        } else {
                            cfg.theme = Some(t);
                        }
                    } else {
                        cfg.theme = Some(t);
                    }
                    changed = true;
                }
                if let Some(f) = set_font {
                    cfg.font = Some(f);
                    changed = true;
                }
                if let Some(sz) = set_font_size {
                    cfg.font_size = Some(sz);
                    changed = true;
                }
                if changed {
                    let saved = crate::theme::save_user_config(&cfg)?;
                    println!("Saved preferences to {}", saved.display());
                }
                let (et, ef, es) = crate::theme::effective_prefs(None, None, None);
                let resolved = crate::theme::resolve_theme(et.as_deref());
                if cli.json {
                    println!(
                        "{}",
                        serde_json::to_string_pretty(&serde_json::json!({
                            "config_path": crate::theme::config_path().map(|p| p.display().to_string()),
                            "theme": et,
                            "resolved_theme_name": resolved.name,
                            "primary_dark": format!("#{}", resolved.primary_dark),
                            "primary_accent": format!("#{}", resolved.primary_accent),
                            "highlight": format!("#{}", resolved.highlight_fg),
                            "font": ef.unwrap_or_else(|| resolved.minor_font.clone()),
                            "font_size": es.unwrap_or(11.0),
                        }))?
                    );
                } else {
                    println!(
                        "Active config ({}):\n  theme: {} ({} · #{} / #{} / #{})\n  font:  {}\n  size:  {:.1} pt",
                        crate::theme::config_path()
                            .map(|p| p.display().to_string())
                            .unwrap_or_else(|| "<none>".into()),
                        et.as_deref().unwrap_or("navy (default)"),
                        resolved.name,
                        resolved.primary_dark,
                        resolved.primary_accent,
                        resolved.highlight_fg,
                        ef.as_deref().unwrap_or(&resolved.minor_font),
                        es.unwrap_or(11.0),
                    );
                }
            }
        }
        Commands::AgentGuide => {
            print_agent_guide();
        }
        Commands::Mcp => {
            mcp::run_mcp_server()?;
        }
    }

    Ok(())
}

fn resolve_render_prefs(
    theme: Option<String>,
    font: Option<String>,
    font_size: Option<f64>,
) -> RenderPrefs {
    let (eff_theme, eff_font, eff_size) = crate::theme::effective_prefs(theme, font, font_size);
    RenderPrefs {
        theme: eff_theme,
        font_family: eff_font,
        font_size: eff_size,
    }
}

fn print_agent_guide() {
    println!(
        r#"# sheetforge — Agent Quick Guide (Zero LibreOffice, Lossless OOXML)

## Standard Agent Loop (4 commands)
1. Inspect structure & sheets:
   sheetforge inspect model.xlsx
2. Read values + formulas:
   sheetforge read model.xlsx Model!A1:F20 --formulas
3. Edit losslessly + recalculate + take highlighted verification photo:
   sheetforge patch model.xlsx --set Assumptions!B2=1800000 -o v2.xlsx --photo check.png
   (Green cells = edited inputs, Yellow cells = recalculated dependents, Red = errors)
4. Audit for #REF!/#DIV/0!, stale caches, hardcoded overrides, ### overflows:
   sheetforge audit v2.xlsx

## Visual Checking ("Photo" tool)
- Single sheet/range PNG:   sheetforge photo model.xlsx Model!A1:F20 -o preview.png
- Every sheet at once:      sheetforge photo model.xlsx --all-sheets -o ./photos/
- Formula overlay photo:    sheetforge photo model.xlsx Model!A1:F20 --show-formulas -o formulas.png
- Highlighted diff photo:   sheetforge diff v1.xlsx v2.xlsx --photo diff.png
- Over MCP (vision agents): call `sheet_photo` -> returns inline base64 PNG image directly!

## Financial Analysis & Structural Edits
- Sensitivity table:        sheetforge whatif model.xlsx --input Assumptions!B2=1000,1500,2000 --output Model!F5
- Goal seek:                sheetforge goalseek model.xlsx --target Model!F5=0 --vary Assumptions!B2 --apply solved.xlsx
- Insert/delete rows/cols:  sheetforge insert-rows model.xlsx --sheet Model --at 5 --count 1 -o out.xlsx
- Create styled .xlsx:      sheetforge create spec.json -o out.xlsx  (supports header_row, freeze_header, auto_width, formats)
- Global machine JSON:      add `--json` to any command.

## MCP Server Config (Claude Code / Codex / Cursor / Hermes)
{{
  "mcpServers": {{
    "sheetforge": {{
      "command": "sheetforge",
      "args": ["mcp"]
    }}
  }}
}}
"#
    );
}

fn parse_col_arg(s: &str) -> Result<u32> {
    if let Ok(n) = s.trim().parse::<u32>() {
        if n == 0 {
            anyhow::bail!("column index must be >= 1");
        }
        return Ok(n);
    }
    address::letters_to_col(s.trim())
}

fn print_structural_report(report: &StructuralReport, json_mode: bool) -> Result<()> {
    if json_mode {
        println!("{}", serde_json::to_string_pretty(report)?);
    } else {
        println!(
            "[{}] {} at {} (count {}) -> {} cell(s) shifted, {} formula(s) rewritten, {} recalculated in {:.1} ms -> {}",
            report.operation,
            report.sheet,
            report.at,
            report.count,
            report.cells_shifted,
            report.formulas_rewritten,
            report.formula_cells_recalculated,
            report.elapsed_ms,
            report.output_path
        );
        println!(
            "Preservation receipt: {}/{} ZIP parts byte-identical (modified: {})",
            report.preservation.identical_parts,
            report.preservation.total_parts,
            if report.preservation.modified_parts.is_empty() {
                "none".to_string()
            } else {
                report.preservation.modified_parts.join(", ")
            }
        );
    }
    Ok(())
}
