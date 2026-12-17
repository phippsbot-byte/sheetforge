use std::io::{self, BufRead, Write};
use std::path::Path;

use anyhow::Result;
use base64::Engine as _;
use serde_json::{Value, json};

use crate::engine::{
    CreateSpec, ScenarioSpec, audit_file, audit_highlights_for_file, convert_file,
    create_from_spec, diff_files, goalseek_file, inspect_file, patch_file_with_options,
    photo_png_bytes_with_prefs, read_range, recalc_file, render_all_sheets_pdf_with_prefs,
    render_file_with_prefs, scenarios_file, set_max_formulas_limit, verify_file, whatif_file,
};
use crate::render::RenderPrefs;
use crate::structural::{StructuralOp, apply_structural_op};
use crate::trace::{TraceDirection, trace_cell};

pub fn run_mcp_server() -> Result<()> {
    let stdin = io::stdin();
    let mut stdout = io::stdout().lock();

    for line in stdin.lock().lines() {
        let line = line?;
        let trimmed = line.trim();
        if trimmed.is_empty() {
            continue;
        }
        let req: Value = match serde_json::from_str(trimmed) {
            Ok(v) => v,
            Err(e) => {
                let err = json!({
                    "jsonrpc": "2.0",
                    "id": Value::Null,
                    "error": { "code": -32700, "message": format!("parse error: {e}") }
                });
                writeln!(stdout, "{}", err)?;
                stdout.flush()?;
                continue;
            }
        };

        let id = req.get("id").cloned();
        let method = req.get("method").and_then(|m| m.as_str()).unwrap_or("");
        let params = req.get("params").cloned().unwrap_or_else(|| json!({}));

        // Notifications have no id and expect no response
        if id.is_none() {
            continue;
        }
        let id = id.unwrap();

        let response = match method {
            "initialize" => json!({
                "jsonrpc": "2.0",
                "id": id,
                "result": {
                    "protocolVersion": "2024-11-05",
                    "capabilities": { "tools": {} },
                    "serverInfo": {
                        "name": "sheetforge",
                        "version": env!("CARGO_PKG_VERSION")
                    }
                }
            }),
            "ping" => json!({
                "jsonrpc": "2.0",
                "id": id,
                "result": {}
            }),
            "tools/list" => json!({
                "jsonrpc": "2.0",
                "id": id,
                "result": { "tools": tool_definitions() }
            }),
            "tools/call" => {
                let name = params.get("name").and_then(|v| v.as_str()).unwrap_or("");
                let args = params.get("arguments").cloned().unwrap_or_else(|| json!({}));
                match dispatch_tool_content(name, &args) {
                    Ok(content_blocks) => json!({
                        "jsonrpc": "2.0",
                        "id": id,
                        "result": { "content": content_blocks }
                    }),
                    Err(e) => json!({
                        "jsonrpc": "2.0",
                        "id": id,
                        "result": {
                            "isError": true,
                            "content": [{
                                "type": "text",
                                "text": format!("error: {e}")
                            }]
                        }
                    }),
                }
            }
            _ => json!({
                "jsonrpc": "2.0",
                "id": id,
                "error": { "code": -32601, "message": format!("method not found: {method}") }
            }),
        };

        writeln!(stdout, "{}", response)?;
        stdout.flush()?;
    }

    Ok(())
}

fn tool_definitions() -> Value {
    json!([
        {
            "name": "sheet_inspect",
            "description": "Fast, token-efficient structural overview of any .xlsx/.xlsm/.xls/.xlsb/.ods workbook: sheets, dimensions, header rows, formula/error counts, and embedded charts/pivots/macros.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "path": { "type": "string", "description": "Absolute path to spreadsheet file" }
                },
                "required": ["path"]
            }
        },
        {
            "name": "sheet_read",
            "description": "Read a sheet or A1 range (e.g. 'Model!A1:F20') from any .xlsx/.xlsm/.xls/.xlsb/.ods file, optionally including formulas.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "path": { "type": "string" },
                    "range": { "type": "string", "description": "Optional sheet or range like 'Sheet1!A1:D20'" },
                    "formulas": { "type": "boolean", "default": false }
                },
                "required": ["path"]
            }
        },
        {
            "name": "sheet_patch",
            "description": "Losslessly patch cell values and/or formulas in an .xlsx/.xlsm workbook without breaking charts, pivots, styles, or macros. By default recalculates all formulas in-process (up to 2M+ formulas, configurable via max_formulas) and returns blast-radius diff + preservation receipt. Set no_recalc=true for surgical patch-only OOXML edits on huge or unsupported workbooks (marks fullCalcOnLoad=1 for Excel).",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "path": { "type": "string" },
                    "edits": {
                        "type": "array",
                        "items": { "type": "string" },
                        "description": "List of 'Sheet!A1=value' or 'Sheet!A1==SUM(B1:B5)' or 'Sheet!A1=clear'"
                    },
                    "output": { "type": "string", "description": "Optional output path" },
                    "in_place": { "type": "boolean", "default": false },
                    "dry_run": { "type": "boolean", "default": false },
                    "no_recalc": { "type": "boolean", "default": false, "description": "Surgical OOXML patch-only mode without invoking the calculation engine" },
                    "max_formulas": { "type": "integer", "description": "Optional max formula cell limit override (default 2000000)" },
                    "max_work": { "type": "integer", "description": "Optional max affected-dependency work-unit budget override" },
                    "lenient": { "type": "boolean", "default": false, "description": "Bypass malformed duplicate/out-of-order rows and unparseable formulas" }
                },
                "required": ["path", "edits"]
            }
        },
        {
            "name": "sheet_recalc",
            "description": "Losslessly recalculate every formula in an .xlsx/.xlsm file and write fresh cached values to disk with zero LibreOffice dependency.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "path": { "type": "string" },
                    "output": { "type": "string" },
                    "in_place": { "type": "boolean", "default": false },
                    "max_formulas": { "type": "integer" },
                    "max_work": { "type": "integer" },
                    "lenient": { "type": "boolean", "default": false }
                },
                "required": ["path"]
            }
        },
        {
            "name": "sheet_audit",
            "description": "Audit a spreadsheet for Excel formula errors, stale/missing cached values (e.g. openpyxl writes), hardcoded overrides inside formula columns, and ### column-width overflow risks.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "path": { "type": "string" },
                    "max_formulas": { "type": "integer" },
                    "max_work": { "type": "integer" }
                },
                "required": ["path"]
            }
        },
        {
            "name": "sheet_diff",
            "description": "Semantic cell-by-cell diff of values and formulas between two spreadsheet files.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "file_a": { "type": "string" },
                    "file_b": { "type": "string" }
                },
                "required": ["file_a", "file_b"]
            }
        },
        {
            "name": "sheet_photo",
            "description": "Take a crisp 2x PNG visual photo of a sheet or range for immediate AI vision inspection (zero LibreOffice). Returns BOTH an inline MCP image block you can see directly AND visual health stats (formulas, errors, ### overflow risks). Supports theme, font, and font_size preferences.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "path": { "type": "string" },
                    "range": { "type": "string", "description": "Optional sheet or range like 'Model!A1:F20'" },
                    "show_formulas": { "type": "boolean", "default": false },
                    "audit_overlay": { "type": "boolean", "default": false, "description": "Overlay audit findings directly onto cells (orange=hardcoded override, purple=engine compat warning, blue=stale cache, red=error)" },
                    "output": { "type": "string", "description": "Optional .png path to also save on disk" },
                    "theme": { "type": "string", "description": "Optional chrome theme: navy, slate, emerald, crimson, modern, light, dark" },
                    "font": { "type": "string", "description": "Optional preferred font family (e.g. 'Aptos', 'Calibri', 'Helvetica Neue', 'Arial')" },
                    "font_size": { "type": "number", "description": "Optional preferred base font size in px (default 11.5)" }
                },
                "required": ["path"]
            }
        },
        {
            "name": "sheet_render",
            "description": "Render a sheet or range to a crisp 2x PNG, vector PDF, or SVG file on disk (zero LibreOffice). Set all_sheets=true with a .pdf output for a multi-page vector PDF board pack.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "path": { "type": "string" },
                    "range": { "type": "string" },
                    "output": { "type": "string", "description": "Destination .png, .pdf, or .svg path" },
                    "all_sheets": { "type": "boolean", "default": false, "description": "Export every non-empty sheet as pages in one multi-page vector PDF" },
                    "show_formulas": { "type": "boolean", "default": false },
                    "audit_overlay": { "type": "boolean", "default": false },
                    "theme": { "type": "string" },
                    "font": { "type": "string" },
                    "font_size": { "type": "number" }
                },
                "required": ["path", "output"]
            }
        },
        {
            "name": "sheet_convert",
            "description": "Convert legacy .xls/.xlsb/.ods or .xlsx into .xlsx (with fresh formula caches), .csv, .json, or .md without LibreOffice.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "input": { "type": "string" },
                    "output": { "type": "string" },
                    "sheet": { "type": "string" }
                },
                "required": ["input", "output"]
            }
        },
        {
            "name": "sheet_create",
            "description": "Create a brand-new .xlsx workbook from a JSON spec (sheets with rows/cells/formulas) with all formulas automatically recalculated and cached.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "output": { "type": "string" },
                    "spec": { "type": "object" }
                },
                "required": ["output", "spec"]
            }
        },
        {
            "name": "sheet_whatif",
            "description": "Run a 1D or 2D sensitivity / what-if matrix across live formulas in-memory without modifying the file. Evaluates dozens of scenarios in milliseconds.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "path": { "type": "string" },
                    "input": { "type": "string", "description": "Primary sweep like 'Assumptions!B2=1000000,1500000,2000000'" },
                    "input2": { "type": "string", "description": "Optional second sweep for 2D grid like 'Assumptions!B3=0.15,0.20,0.25'" },
                    "outputs": { "type": "array", "items": { "type": "string" }, "description": "Output cell(s) to observe, e.g. ['Model!F5']" },
                    "max_formulas": { "type": "integer" },
                    "max_work": { "type": "integer" },
                    "lenient": { "type": "boolean", "default": false }
                },
                "required": ["path", "input", "outputs"]
            }
        },
        {
            "name": "sheet_goalseek",
            "description": "Numerically solve for the input cell value that makes a target formula cell equal a desired value (e.g. break-even revenue or hurdle IRR).",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "path": { "type": "string" },
                    "target": { "type": "string", "description": "Target constraint like 'Model!F5=0'" },
                    "vary": { "type": "string", "description": "Input cell to vary, e.g. 'Assumptions!B2'" },
                    "tolerance": { "type": "number", "default": 1e-6 },
                    "apply_output": { "type": "string", "description": "Optional path to write a losslessly patched workbook with the solved value" },
                    "max_formulas": { "type": "integer" },
                    "max_work": { "type": "integer" },
                    "lenient": { "type": "boolean", "default": false }
                },
                "required": ["path", "target", "vary"]
            }
        },
        {
            "name": "sheet_scenarios",
            "description": "Run batch named scenarios with arbitrary multi-cell/multi-sheet input combinations and multiple recorded outputs in one fast in-memory pass (formatted with workbook styles).",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "path": { "type": "string" },
                    "outputs": { "type": "array", "items": { "type": "string" }, "description": "Output cells to record, e.g. ['Model!F2', 'Model!F5', 'Model!F7']" },
                    "output_labels": { "type": "object", "description": "Optional map of output cell -> display label" },
                    "scenarios": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "name": { "type": "string" },
                                "inputs": { "type": "object", "description": "Map of 'Sheet!A1' -> value" }
                            },
                            "required": ["name", "inputs"]
                        }
                    },
                    "include_baseline": { "type": "boolean", "default": true },
                    "max_formulas": { "type": "integer" },
                    "max_work": { "type": "integer" },
                    "lenient": { "type": "boolean", "default": false }
                },
                "required": ["path", "outputs", "scenarios"]
            }
        },
        {
            "name": "sheet_structural",
            "description": "Losslessly insert or delete rows/columns in a worksheet while automatically shifting all cell coordinates, merges, dimensions, and formulas across ALL sheets (including cross-sheet refs) and recalculating cached values.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "path": { "type": "string" },
                    "sheet": { "type": "string" },
                    "operation": { "type": "string", "enum": ["insert-rows", "delete-rows", "insert-cols", "delete-cols"] },
                    "at": { "type": "integer", "description": "1-based row or column index where operation starts" },
                    "count": { "type": "integer", "default": 1 },
                    "output": { "type": "string" },
                    "in_place": { "type": "boolean", "default": false }
                },
                "required": ["path", "sheet", "operation", "at"]
            }
        },
        {
            "name": "sheet_trace",
            "description": "Trace formula precedents (upstream inputs all the way to root hardcoded assumptions) and/or dependents (downstream impact) across all sheets of a workbook.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "path": { "type": "string" },
                    "cell": { "type": "string", "description": "Target cell e.g. 'Model!F5' or \"'DCF'!C24\"" },
                    "direction": { "type": "string", "enum": ["precedents", "dependents", "both"], "default": "both" },
                    "depth": { "type": "integer", "default": 6, "description": "Max traversal depth (1..12)" }
                },
                "required": ["path", "cell"]
            }
        },
        {
            "name": "sheet_verify",
            "description": "Verify Sheetforge recalculation parity against the workbook's stored cached values. Returns SAFE, CAUTION, or USE_NO_RECALC along with exact match count, mismatch count, worst delta, stored writer, phase timings, and top offending formulas.",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "path": { "type": "string" },
                    "tolerance": { "type": "number", "default": 1e-6 },
                    "limit": { "type": "integer", "default": 25 },
                    "max_formulas": { "type": "integer" },
                    "max_work": { "type": "integer" },
                    "lenient": { "type": "boolean", "default": false }
                },
                "required": ["path"]
            }
        },
        {
            "name": "sheet_apply_theme",
            "description": "Losslessly embed/replace xl/theme/theme1.xml in an existing .xlsx/.xlsm workbook using a built-in preset or any Office .thmx file (defaults to saved user config).",
            "inputSchema": {
                "type": "object",
                "properties": {
                    "path": { "type": "string" },
                    "theme": { "type": "string", "description": "Optional theme name or path to .thmx file (defaults to user config)" },
                    "output": { "type": "string" },
                    "in_place": { "type": "boolean", "default": false }
                },
                "required": ["path"]
            }
        }
    ])
}

fn req_str<'a>(args: &'a Value, key: &str) -> Result<&'a str> {
    args.get(key)
        .and_then(|v| v.as_str())
        .ok_or_else(|| anyhow::anyhow!("missing required string argument '{key}'"))
}

fn extract_render_prefs(args: &Value) -> RenderPrefs {
    let (eff_theme, eff_font, eff_size) = crate::theme::effective_prefs(
        args.get("theme").and_then(|v| v.as_str()).map(String::from),
        args.get("font").and_then(|v| v.as_str()).map(String::from),
        args.get("font_size").and_then(|v| v.as_f64()),
    );
    RenderPrefs {
        theme: eff_theme,
        font_family: eff_font,
        font_size: eff_size,
    }
}

/// RAII guard that snapshots and restores process-wide engine options (`max_formulas`, `max_work`,
/// `lenient`) around every single MCP tool call so no per-call override ever leaks into subsequent
/// requests (fixes H10!).
struct ScopedMcpOptions {
    saved: crate::engine::EngineRuntimeSnapshot,
}

impl ScopedMcpOptions {
    fn apply(args: &Value) -> Self {
        let saved = crate::engine::snapshot_engine_options();
        if let Some(limit) = args.get("max_formulas").and_then(|v| v.as_u64()) {
            set_max_formulas_limit(limit as usize);
        }
        if let Some(work) = args.get("max_work").and_then(|v| v.as_u64()) {
            crate::engine::set_max_work_limit(work);
        }
        if let Some(lenient) = args.get("lenient").and_then(|v| v.as_bool()) {
            crate::engine::set_lenient_mode(lenient);
        }
        Self { saved }
    }
}

impl Drop for ScopedMcpOptions {
    fn drop(&mut self) {
        crate::engine::restore_engine_options(self.saved);
    }
}

fn dispatch_tool_content(name: &str, args: &Value) -> Result<Vec<Value>> {
    let _opts_guard = ScopedMcpOptions::apply(args);
    if name == "sheet_photo" {
        let p = Path::new(req_str(args, "path")?);
        let range = args.get("range").and_then(|v| v.as_str());
        let show_formulas = args
            .get("show_formulas")
            .and_then(|v| v.as_bool())
            .unwrap_or(false);
        let audit_overlay = args
            .get("audit_overlay")
            .and_then(|v| v.as_bool())
            .unwrap_or(false);
        let prefs = extract_render_prefs(args);
        let audit_hl = if audit_overlay {
            Some(audit_highlights_for_file(p)?)
        } else {
            None
        };
        let hl_ref = audit_hl.as_ref().map(|(m, _)| m);
        let (png_bytes, mut report) =
            photo_png_bytes_with_prefs(p, range, show_formulas, hl_ref, prefs)?;
        if let Some(out_str) = args.get("output").and_then(|v| v.as_str()) {
            std::fs::write(out_str, &png_bytes)?;
            report.output_path = out_str.to_string();
        }
        let b64 = base64::engine::general_purpose::STANDARD.encode(&png_bytes);
        return Ok(vec![
            json!({
                "type": "image",
                "data": b64,
                "mimeType": "image/png"
            }),
            json!({
                "type": "text",
                "text": serde_json::to_string_pretty(&report)?
            }),
        ]);
    }

    let payload = dispatch_tool(name, args)?;
    Ok(vec![json!({
        "type": "text",
        "text": serde_json::to_string_pretty(&payload)?
    })])
}

fn dispatch_tool(name: &str, args: &Value) -> Result<Value> {
    match name {
        "sheet_inspect" => {
            let p = Path::new(req_str(args, "path")?);
            Ok(serde_json::to_value(inspect_file(p)?)?)
        }
        "sheet_read" => {
            let p = Path::new(req_str(args, "path")?);
            let range = args.get("range").and_then(|v| v.as_str());
            let formulas = args.get("formulas").and_then(|v| v.as_bool()).unwrap_or(false);
            Ok(serde_json::to_value(read_range(p, range, formulas)?)?)
        }
        "sheet_patch" => {
            let p = Path::new(req_str(args, "path")?);
            let edits: Vec<String> = args
                .get("edits")
                .and_then(|v| v.as_array())
                .ok_or_else(|| anyhow::anyhow!("missing required array argument 'edits'"))?
                .iter()
                .filter_map(|v| v.as_str().map(String::from))
                .collect();
            let output = args.get("output").and_then(|v| v.as_str()).map(Path::new);
            let in_place = args.get("in_place").and_then(|v| v.as_bool()).unwrap_or(false);
            let dry_run = args.get("dry_run").and_then(|v| v.as_bool()).unwrap_or(false);
            let no_recalc = args.get("no_recalc").and_then(|v| v.as_bool()).unwrap_or(false);
            Ok(serde_json::to_value(patch_file_with_options(
                p, &edits, output, in_place, dry_run, no_recalc,
            )?)?)
        }
        "sheet_recalc" => {
            let p = Path::new(req_str(args, "path")?);
            let output = args.get("output").and_then(|v| v.as_str()).map(Path::new);
            let in_place = args.get("in_place").and_then(|v| v.as_bool()).unwrap_or(false);
            Ok(serde_json::to_value(recalc_file(p, output, in_place)?)?)
        }
        "sheet_audit" => {
            let p = Path::new(req_str(args, "path")?);
            Ok(serde_json::to_value(audit_file(p)?)?)
        }
        "sheet_diff" => {
            let a = Path::new(req_str(args, "file_a")?);
            let b = Path::new(req_str(args, "file_b")?);
            Ok(serde_json::to_value(diff_files(a, b)?)?)
        }
        "sheet_render" => {
            let p = Path::new(req_str(args, "path")?);
            let range = args.get("range").and_then(|v| v.as_str());
            let out = Path::new(req_str(args, "output")?);
            let all_sheets = args
                .get("all_sheets")
                .and_then(|v| v.as_bool())
                .unwrap_or(false);
            let show_formulas = args
                .get("show_formulas")
                .and_then(|v| v.as_bool())
                .unwrap_or(false);
            let audit_overlay = args
                .get("audit_overlay")
                .and_then(|v| v.as_bool())
                .unwrap_or(false);
            let prefs = extract_render_prefs(args);
            let audit_hl = if audit_overlay {
                Some(audit_highlights_for_file(p)?)
            } else {
                None
            };
            let hl_ref = audit_hl.as_ref().map(|(m, _)| m);
            let rep = if all_sheets {
                render_all_sheets_pdf_with_prefs(p, out, show_formulas, hl_ref, prefs)?
            } else {
                render_file_with_prefs(p, range, out, show_formulas, hl_ref, prefs)?
            };
            Ok(serde_json::to_value(rep)?)
        }
        "sheet_convert" => {
            let inp = Path::new(req_str(args, "input")?);
            let out = Path::new(req_str(args, "output")?);
            let sheet = args.get("sheet").and_then(|v| v.as_str());
            Ok(serde_json::to_value(convert_file(inp, out, sheet)?)?)
        }
        "sheet_create" => {
            let out = Path::new(req_str(args, "output")?);
            let spec_val = args
                .get("spec")
                .ok_or_else(|| anyhow::anyhow!("missing required object argument 'spec'"))?;
            let mut spec: CreateSpec = serde_json::from_value(spec_val.clone())?;
            let (eff_theme, eff_font, eff_size) = crate::theme::effective_prefs(
                args.get("theme")
                    .and_then(|v| v.as_str())
                    .map(String::from)
                    .or(spec.theme.take()),
                args.get("font")
                    .and_then(|v| v.as_str())
                    .map(String::from)
                    .or(spec.font_name.take()),
                args.get("font_size")
                    .and_then(|v| v.as_f64())
                    .or(spec.font_size.take()),
            );
            spec.theme = eff_theme;
            spec.font_name = eff_font;
            spec.font_size = eff_size;
            Ok(serde_json::to_value(create_from_spec(&spec, out)?)?)
        }
        "sheet_whatif" => {
            let p = Path::new(req_str(args, "path")?);
            let input = req_str(args, "input")?;
            let input2 = args.get("input2").and_then(|v| v.as_str());
            let outputs: Vec<String> = args
                .get("outputs")
                .and_then(|v| v.as_array())
                .ok_or_else(|| anyhow::anyhow!("missing required array argument 'outputs'"))?
                .iter()
                .filter_map(|v| v.as_str().map(String::from))
                .collect();
            Ok(serde_json::to_value(whatif_file(p, input, input2, &outputs)?)?)
        }
        "sheet_goalseek" => {
            let p = Path::new(req_str(args, "path")?);
            let target = req_str(args, "target")?;
            let vary = req_str(args, "vary")?;
            let tol = args.get("tolerance").and_then(|v| v.as_f64()).unwrap_or(1e-6);
            let apply = args
                .get("apply_output")
                .and_then(|v| v.as_str())
                .map(Path::new);
            Ok(serde_json::to_value(goalseek_file(
                p, target, vary, tol, 64, apply,
            )?)?)
        }
        "sheet_scenarios" => {
            let p = Path::new(req_str(args, "path")?);
            let spec: ScenarioSpec = serde_json::from_value(json!({
                "outputs": args.get("outputs").cloned().unwrap_or_else(|| json!([])),
                "output_labels": args.get("output_labels").cloned().unwrap_or_else(|| json!({})),
                "scenarios": args.get("scenarios").cloned().unwrap_or_else(|| json!([])),
                "include_baseline": args.get("include_baseline").and_then(|v| v.as_bool()).unwrap_or(true),
            }))?;
            Ok(serde_json::to_value(scenarios_file(p, &spec)?)?)
        }
        "sheet_structural" => {
            let p = Path::new(req_str(args, "path")?);
            let sheet = req_str(args, "sheet")?;
            let op_str = req_str(args, "operation")?;
            let at = args
                .get("at")
                .and_then(|v| v.as_u64())
                .ok_or_else(|| anyhow::anyhow!("missing integer 'at'"))? as u32;
            let count = args.get("count").and_then(|v| v.as_u64()).unwrap_or(1) as u32;
            let op = match op_str {
                "insert-rows" => StructuralOp::InsertRows { at, count },
                "delete-rows" => StructuralOp::DeleteRows { at, count },
                "insert-cols" => StructuralOp::InsertCols { at, count },
                "delete-cols" => StructuralOp::DeleteCols { at, count },
                other => anyhow::bail!("invalid operation '{other}'"),
            };
            let output = args.get("output").and_then(|v| v.as_str()).map(Path::new);
            let in_place = args.get("in_place").and_then(|v| v.as_bool()).unwrap_or(false);
            Ok(serde_json::to_value(apply_structural_op(
                p, sheet, op, output, in_place,
            )?)?)
        }
        "sheet_trace" => {
            let p = Path::new(req_str(args, "path")?);
            let cell = req_str(args, "cell")?;
            let dir_str = args
                .get("direction")
                .and_then(|v| v.as_str())
                .unwrap_or("both");
            let dir = TraceDirection::parse(dir_str)?;
            let depth = args.get("depth").and_then(|v| v.as_u64()).unwrap_or(6) as usize;
            Ok(serde_json::to_value(trace_cell(p, cell, dir, depth)?)?)
        }
        "sheet_verify" => {
            let p = Path::new(req_str(args, "path")?);
            let tol = args.get("tolerance").and_then(|v| v.as_f64()).unwrap_or(1e-6);
            let limit = args.get("limit").and_then(|v| v.as_u64()).unwrap_or(25) as usize;
            Ok(serde_json::to_value(verify_file(p, tol, limit)?)?)
        }
        "sheet_apply_theme" => {
            let p = Path::new(req_str(args, "path")?);
            let theme_arg = args.get("theme").and_then(|v| v.as_str()).map(String::from);
            let (eff_theme, _, _) = crate::theme::effective_prefs(theme_arg, None, None);
            let bytes = std::fs::read(p)?;
            let (out_bytes, theme_name) =
                crate::style_writer::apply_theme_to_existing_xlsx(&bytes, eff_theme.as_deref())?;
            let in_place = args.get("in_place").and_then(|v| v.as_bool()).unwrap_or(false);
            let dest = if in_place {
                p.to_path_buf()
            } else if let Some(out) = args.get("output").and_then(|v| v.as_str()) {
                Path::new(out).to_path_buf()
            } else {
                let stem = p.file_stem().and_then(|s| s.to_str()).unwrap_or("workbook");
                let ext = p.extension().and_then(|s| s.to_str()).unwrap_or("xlsx");
                p.parent()
                    .unwrap_or_else(|| Path::new("."))
                    .join(format!("{stem}.themed.{ext}"))
            };
            std::fs::write(&dest, &out_bytes)?;
            Ok(json!({
                "input_path": p.display().to_string(),
                "output_path": dest.display().to_string(),
                "theme_applied": theme_name
            }))
        }
        other => anyhow::bail!("unknown tool '{other}'"),
    }
}
