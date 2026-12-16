# sheetforge

**Lossless, zero-LibreOffice spreadsheet engine, CLI, and MCP server built for AI agents.**

Single 17 MB native Rust binary. No 1 GB LibreOffice container. No `openpyxl` corruption of charts, pivot tables, `<x14:dataValidations>`, styles, or VBA macros.

## Real Head-to-Head Benchmark (`bench/benchmark.py`)

Measured on Apple M3 Ultra (`sheetforge v0.3.0` vs `openpyxl`):

### 1. Corporate Torture Workbook Survival
Workbook with 16 ZIP parts: embedded `BarChart`, `<x14:dataValidations>`, hidden sheet, named ranges, `$#,##0;($#,##0)` custom number formats, and `xl/vbaProject.bin` VBA macros.

| Tool | Time | Byte-Identical ZIP Parts | Charts | `x14` Validations | VBA Macros | Stale Caches After Edit |
|---|---:|---:|:---:|:---:|:---:|---:|
| `openpyxl` | 5.3 ms | 11 / 16 | ✅ | ❌ **Deleted** | ❌ **Deleted** | ❌ **21 stale** |
| **`sheetforge patch`** | **8.1 ms** | **13 / 16** | ✅ | ✅ **Preserved** | ✅ **Preserved** | ✅ **0 stale** |

`sheetforge render` (with Excel `$#,##0` formatting, zero LibreOffice): **34.4 ms (2x PNG)** | **31.5 ms (Vector PDF)**

### 2. 10,003-Formula Scale Benchmark

| Operation | Latency | Notes |
|---|---:|---|
| `openpyxl` load + edit + save (**no recalc**) | 100.4 ms | Leaves stale caches on disk |
| **`sheetforge patch` (full 10,003-formula recalc + lossless save)** | **59.7 ms** | **1.7x faster than `openpyxl`** *while recalculating all 10k formulas* |
| **`sheetforge audit` (verify all 10,003 formulas + caches)** | **39.3 ms** | Errors, stale caches, hardcoded overrides, `###` overflow |
| **`sheetforge whatif` (10 scenarios on 10k-formula workbook)** | **28.8 ms** | In-memory sensitivity sweep |
| **`sheetforge goalseek` (exact root solve on 10k-formula workbook)** | **29.4 ms** | Converged in 3 iterations |
| **`sheetforge insert-rows` / `insert-cols` (with formula shifting)** | **2.3–2.5 ms** | Rewrites same-sheet + cross-sheet refs & recalculates losslessly |

## Commands

```bash
# Structural overview + SHA-256 + hidden sheets + named ranges + calcPr + rich objects
sheetforge inspect model.xlsx

# Read range as Markdown, CSV, or JSON (with optional --formulas)
sheetforge read model.xlsx Model!A1:F20 --formulas

# Lossless value & surgical formula patching (+ JSON batch edits via --edits-file)
sheetforge patch model.xlsx \
  --set Assumptions!B2=1800000 \
  --set 'Model!B8==AVERAGE(B2:E2)' \
  -o v2.xlsx

# Lossless row/column insert & delete with automatic formula shifting across ALL sheets
sheetforge insert-rows model.xlsx --sheet Model --at 4 --count 1 -o v2.xlsx
sheetforge delete-rows model.xlsx --sheet Model --at 4 --count 1 -o v2.xlsx
sheetforge insert-cols model.xlsx --sheet Model --at C --count 1 -o v2.xlsx
sheetforge delete-cols model.xlsx --sheet Model --at C --count 1 -o v2.xlsx

# Dry-run blast radius without writing to disk
sheetforge patch model.xlsx --set Assumptions!B2=1800000 --dry-run

# Lossless in-process formula recalculation (400+ Excel functions, dynamic arrays, LET/LAMBDA)
sheetforge recalc model.xlsx --in-place

# Institutional model audit (errors, stale caches, hardcoded overrides, ### overflow)
sheetforge audit model.xlsx

# 1D & 2D in-memory sensitivity matrix (25 scenarios in ~10 ms)
sheetforge whatif model.xlsx \
  --input Assumptions!B2=1000000,1400000,1800000 \
  --input2 Assumptions!B3=0.15,0.22,0.30 \
  --output Model!F5

# Numerical Goal Seek (solve break-even / target hurdle & optionally save losslessly)
sheetforge goalseek model.xlsx --target Model!F5=0 --vary Assumptions!B2 --apply breakeven.xlsx

# Zero-LibreOffice visual rendering (2x PNG, Vector PDF, or SVG with Excel number formats)
sheetforge render model.xlsx Model!A1:F20 -o preview.png
sheetforge render model.xlsx Model!A1:F20 -o preview.pdf

# Semantic cell-by-cell diff (values + formulas)
sheetforge diff v1.xlsx v2.xlsx

# Native legacy .xls / .xlsb / .ods conversion (no LibreOffice)
sheetforge convert legacy.xls -o modern.xlsx

# Create a freshly recalculated workbook from JSON
sheetforge create spec.json -o model.xlsx

# Built-in stdio MCP server (12 tools for Claude Code, Codex, Cursor, Hermes)
sheetforge mcp
```

## Build & Run Benchmark

```bash
cargo build --release
env -u PYTHONPATH uv run --with openpyxl python3 bench/benchmark.py
```

## License

Dual-licensed under MIT OR Apache-2.0.
