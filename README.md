# sheetforge

**Lossless, zero-LibreOffice spreadsheet engine, visual verifier, CLI, and MCP server built for AI agents.**

Single native Rust binary (~17 MB macOS arm64, ~24 MB Linux x86_64). No 1 GB LibreOffice container. No `openpyxl` corruption of charts, pivot tables, `<x14:dataValidations>`, styles, or VBA macros.

## Why AI Agents Love It
- **Built-in `photo` tool (`sheet_photo` over MCP) with native Excel fidelity:** Parses real `xl/theme/theme1.xml` color palettes, theme tints, RGB fills, bold/italic/font-size/font-family, `<row ht="..."/>` dynamic row heights, `wrapText="1"` multi-line wrapping, Excel left-aligned text spill across adjacent empty cells, `<mergeCell>` spans, accounting double borders, built-in & custom date/number formats, blue formula corners, red error flags, `###` overflow warnings, **green edited-input highlights**, and **yellow recalculated-cell highlights**. Over MCP, `sheet_photo` returns an **inline base64 PNG image block** so vision-capable agents literally *see* the sheet in one tool call.
- **Native Office `.thmx` themes + persistent preferences (`sheetforge config` / `apply-theme`):** Pass ANY real corporate `.thmx` theme file (or built-in preset `navy`, `slate`, `emerald`, `crimson`, `monochrome`, `modern`/`aptos`) to `create`, `photo`, `render`, or `apply-theme`. Sheetforge embeds the `.thmx`'s exact `theme/theme/theme1.xml` byte-identically into `xl/theme/theme1.xml`, derives matching `xl/styles.xml` colors + major/minor fonts, and saves defaults cleanly to `~/.config/sheetforge/config.toml` (`sheetforge config --set-theme Company.thmx --set-font Calibri --set-font-size 11`).
- **1-second Excel-cache parity gate (`sheetforge verify` / `sheet_verify`):** Recalculates the entire workbook in memory and compares every formula cell against Excel's already-saved `<v>` cached values on disk, outputting a crisp **`SAFE` / `CAUTION` / `USE_NO_RECALC`** verdict, exact match count, max absolute/relative delta, and top offending formulas.
- **Visual audit overlay (`sheetforge photo --audit` / MCP `audit_overlay: true`):** Overlays audit findings directly onto the PNG (red = formula error, orange = hardcoded override in formula column, purple = `engine_compat_warning`, blue = stale/missing cache).
- **Cross-sheet formula dependency tracer (`sheetforge trace` / `sheet_trace`):** Unwind precedents upstream across every tab all the way to root hardcoded inputs (with automatic row label hints) AND trace dependents downstream in milliseconds.
- **Scale up to 1,000,000+ formulas per worksheet:** Default limit raised to **2,000,000 formulas** for trusted local workbooks (configurable via `--max-formulas` or `SHEETFORGE_MAX_FORMULAS`). Verified on a **1,000,001-formula single-worksheet `.xlsx` (58.2 MB XML)**: full recalculation in **5.14 s**, `--no-recalc` surgical patch in **0.89 s**.
- **Patch-only mode (`--no-recalc`):** Surgical OOXML editing that bypasses the calculation engine entirely for unsupported UDFs, exotic constructs, or massive workbooks — sets `fullCalcOnLoad="1"` so Excel refreshes cleanly on open while keeping all other ZIP parts byte-identical.
- **Batch multi-input / multi-output scenarios (`sheetforge scenarios` / `sheet_scenarios`):** Evaluate arbitrary named multi-cell/multi-sheet scenario packs and record multiple formatted outputs in one fast in-memory pass (5 scenarios × 4 outputs in **2.5 ms**).
- **Zero-LibreOffice financial engine + Excel array `ROW`/`COLUMN` extensions:** 400+ Excel functions verified (`XIRR` with/without `guess`, `XNPV`, `IRR`, `NPV`, `PMT`, `PV`, `SUMPRODUCT`, `SUMIF`/`SUMIFS`, `COUNTIF`/`COUNTIFS`, `INDEX/MATCH`, `XLOOKUP`, `CHOOSE`, `TEXT`, `REPT`, `INDIRECT`, `LET`/`LAMBDA`, `FILTER`/`SORT`/`UNIQUE`, `EDATE`/`EOMONTH`/`YEARFRAC`/`NETWORKDAYS`) plus iterative circularity convergence (`iterate=1`) AND Sheetforge's built-in Excel-parity array `ROW()` / `COLUMN()` extensions so classic institutional array idioms like `=SUMPRODUCT(--(WEEKDAY(ROW(INDIRECT(a&":"&b)))=2))` evaluate natively and write fresh `<v>` caches losslessly.
- **Multi-sheet vector PDF board packs (`sheetforge render model.xlsx --all -o board_pack.pdf`):** Exports every non-empty tab into a single crisp multi-page vector PDF (auto-sized per sheet, optional `--audit` overlay, zero LibreOffice). Verified on an 11-sheet Wall Street DCF model in **1.5 s**.
- **Limits & ceiling:** Defaults scale to **2,000,000 formula cells**, **20M total cells**, **200M affected work**, and **256 MB** workbook size (configurable via `--max-formulas` / `SHEETFORGE_MAX_FORMULAS`). For unsupported formulas or massive workbooks, `patch --no-recalc` edits OOXML losslessly with `fullCalcOnLoad="1"`.
- **Structural edits + chart tracking:** `insert-rows` / `delete-rows` / `insert-cols` / `delete-cols` shift cell coordinates, `<mergeCell>`, `<autoFilter>`, same-sheet & cross-sheet formulas, **and embedded `xl/charts/chart*.xml` ranges**.

## Install

```bash
# One-line installer (macOS Apple Silicon & Linux x86_64)
curl -fsSL https://raw.githubusercontent.com/phippsbot-byte/sheetforge/main/install.sh | sh

# Or build from source
cargo build --release

# Print compact AI agent cheat sheet & MCP config
sheetforge agent-guide
```

MCP config (`mcp-config.json` for Claude Code, Codex, Cursor, Hermes):
```json
{
  "mcpServers": {
    "sheetforge": {
      "command": "sheetforge",
      "args": ["mcp"]
    }
  }
}
```

## Real Head-to-Head Benchmark (`bench/benchmark.py`)

Measured on Apple M3 Ultra (`sheetforge` vs `openpyxl`):

### 1. Corporate Torture Workbook Survival
Workbook with 16 ZIP parts: embedded `BarChart`, `<x14:dataValidations>`, hidden sheet, named ranges, `$#,##0;($#,##0)` custom number formats, and `xl/vbaProject.bin` VBA macros.

| Tool | Time | Byte-Identical ZIP Parts | Charts | `x14` Validations | VBA Macros | Stale Caches After Edit |
|---|---:|---:|:---:|:---:|:---:|---:|
| `openpyxl` | 5.3 ms | 11 / 16 | ✅ | ❌ **Deleted** | ❌ **Deleted** | ❌ **21 stale** |
| **`sheetforge patch`** | **8.1 ms** | **13 / 16** | ✅ | ✅ **Preserved** | ✅ **Preserved** | ✅ **0 stale** |

`sheetforge photo` / `render` (with Excel `$#,##0` formatting, zero LibreOffice): **26–36 ms (2x PNG)** | **31.5 ms (Vector PDF)**

### 2. Scale & Financial Regression Benchmarks

| Operation | Latency | Notes |
|---|---:|---|
| `openpyxl` load + edit + save (**no recalc**, 10k formulas) | 100.4 ms | Leaves stale caches on disk |
| **`sheetforge patch` (full 10,003-formula recalc + lossless save)** | **59.7 ms** | **1.7x faster than `openpyxl`** *while recalculating all 10k formulas* |
| **`sheetforge patch` (150,001 formulas on one sheet)** | **696.8 ms** | Full recalc + 150,001 caches updated |
| **`sheetforge patch` (1,000,001 formulas on one sheet, 58.2 MB XML)** | **5,143.8 ms** | Full recalc, exact sum diff `0.000000` |
| **`sheetforge patch --no-recalc` (1,000,001 formulas on one sheet)** | **891.6 ms** | Surgical OOXML patch + `fullCalcOnLoad="1"` |
| **`sheetforge scenarios` (5 multi-input scenarios × 4 outputs)** | **2.5 ms** | Formatted outputs in one in-memory pass |
| **Financial regression suite (17/17 checks + circularity)** | **18.7 ms** | `XIRR`, `XNPV`, `IRR`, `NPV`, `PMT`, `SUMPRODUCT`, `SUMIFS`, `INDEX/MATCH`, `XLOOKUP`, `LET`/`LAMBDA`, `FILTER`, `UNIQUE`, `EDATE`/`EOMONTH`/`YEARFRAC`/`NETWORKDAYS`, iterative debt-interest circularity |

## Commands

```bash
# Quick AI agent cheat sheet & MCP config
sheetforge agent-guide

# Structural overview + SHA-256 + hidden sheets + named ranges + calcPr + rich objects
sheetforge inspect model.xlsx

# Read range as Markdown, CSV, or JSON (with optional --formulas)
sheetforge read model.xlsx Model!A1:F20 --formulas

# Take a crisp 2x PNG photo of a sheet/range — with optional theme, font & sizing prefs
sheetforge photo model.xlsx Model!A1:F20 -o preview.png
sheetforge photo model.xlsx --all-sheets -o ./photos/
sheetforge photo model.xlsx --theme emerald --font "Georgia" --font-size 12.5 -o styled.png
sheetforge photo model.xlsx Model!A1:F20 --show-formulas -o formulas.png

# Trace formula precedents (to root hardcoded inputs) & dependents across all sheets
sheetforge trace model.xlsx "'DCF Valuation'!B25" --direction both --depth 4

# Save a corporate Office .thmx theme & font/size as your persistent default
sheetforge config --set-theme /path/to/Company.thmx --set-font Calibri --set-font-size 11

# Create a board-ready themed workbook (automatically uses saved .thmx default, or override with --theme)
sheetforge create spec.json -o board.xlsx
sheetforge create spec.json -o board.xlsx --theme /path/to/Company.thmx --font "Georgia" --font-size 12

# Losslessly apply any .thmx theme onto an existing workbook
sheetforge apply-theme model.xlsx --theme /path/to/Company.thmx -o model.themed.xlsx

# Lossless patch + recalculate + highlighted verification photo (green=edited, yellow=recalculated)
sheetforge patch model.xlsx \
  --set Assumptions!B2=1800000 \
  --set Assumptions!B3=0.30 \
  -o v2.xlsx \
  --photo check.png

# Highlighted visual diff photo between two versions
sheetforge diff v1.xlsx v2.xlsx --photo diff.png

# Lossless row/column insert & delete (rewrites formulas + chart ranges across ALL sheets)
sheetforge insert-rows model.xlsx --sheet Model --at 4 --count 1 -o v2.xlsx
sheetforge delete-rows model.xlsx --sheet Model --at 4 --count 1 -o v2.xlsx
sheetforge insert-cols model.xlsx --sheet Model --at C --count 1 -o v2.xlsx
sheetforge delete-cols model.xlsx --sheet Model --at C --count 1 -o v2.xlsx

# Institutional model audit (errors, stale caches, hardcoded overrides, ### overflow)
sheetforge audit model.xlsx

# 1D & 2D in-memory sensitivity matrix & numerical Goal Seek
sheetforge whatif model.xlsx --input Assumptions!B2=1000000,1400000,1800000 --input2 Assumptions!B3=0.15,0.22,0.30 --output Model!F5
sheetforge goalseek model.xlsx --target Model!F5=0 --vary Assumptions!B2 --apply breakeven.xlsx

# Create a styled, auto-sized, freshly calculated .xlsx from JSON
sheetforge create spec.json -o model.xlsx

# Surgical patch-only mode (skip calc engine, set fullCalcOnLoad=1 for Excel)
sheetforge patch huge_model.xlsx --no-recalc --set Inputs!B2=0.095 -o v2.xlsx

# Custom formula limit override (default 2,000,000; or env SHEETFORGE_MAX_FORMULAS)
sheetforge --max-formulas 3000000 patch massive.xlsx --set A1=1.25 -o v2.xlsx

# Batch multi-input / multi-output named scenarios
sheetforge scenarios model.xlsx --spec scenarios.json

# Built-in stdio MCP server (14 tools including inline-image `sheet_photo` and `sheet_scenarios`)
sheetforge mcp
```

## License

Dual-licensed under MIT OR Apache-2.0.
