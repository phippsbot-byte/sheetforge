# sheetforge

**Lossless, zero-LibreOffice spreadsheet engine, visual verifier, CLI, and MCP server built for AI agents.**

Single 17 MB native Rust binary. No 1 GB LibreOffice container. No `openpyxl` corruption of charts, pivot tables, `<x14:dataValidations>`, styles, or VBA macros.

## Why AI Agents Love It
- **Built-in `photo` tool (`sheet_photo` over MCP):** Takes a crisp 2x PNG photo of any sheet or range in ~30 ms with Excel number formatting (`$#,##0;($#,##0)`, `0.0%`), blue formula corners, red error flags, `###` overflow warnings, **green edited-input highlights**, and **yellow recalculated-cell highlights**. Over MCP, `sheet_photo` returns an **inline base64 PNG image block** so vision-capable agents literally *see* the sheet in one tool call.
- **Lossless OOXML editing:** Untouched ZIP parts stay byte-identical (verified by a SHA-256 preservation receipt on every write).
- **Zero-LibreOffice recalculation:** 400+ Excel functions, dynamic arrays, `LET`/`LAMBDA`, in-memory `whatif`, and numerical `goalseek`.
- **Structural edits + chart tracking:** `insert-rows` / `delete-rows` / `insert-cols` / `delete-cols` shift cell coordinates, `<mergeCell>`, `<autoFilter>`, same-sheet & cross-sheet formulas, **and embedded `xl/charts/chart*.xml` ranges**.
- **Styled workbook creation:** `sheetforge create` builds board-ready `.xlsx` files with bold navy headers, frozen panes, auto-fitted column widths, and currency/percent/total styles — zero `openpyxl` needed.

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

### 2. 10,003-Formula Scale Benchmark

| Operation | Latency | Notes |
|---|---:|---|
| `openpyxl` load + edit + save (**no recalc**) | 100.4 ms | Leaves stale caches on disk |
| **`sheetforge patch` (full 10,003-formula recalc + lossless save)** | **59.7 ms** | **1.7x faster than `openpyxl`** *while recalculating all 10k formulas* |
| **`sheetforge audit` (verify all 10,003 formulas + caches)** | **39.3 ms** | Errors, stale caches, hardcoded overrides, `###` overflow |
| **`sheetforge whatif` (10 scenarios on 10k-formula workbook)** | **28.8 ms** | In-memory sensitivity sweep |
| **`sheetforge goalseek` (exact root solve on 10k-formula workbook)** | **29.4 ms** | Converged in 3 iterations |
| **`sheetforge insert-rows` / `insert-cols` (formula + chart shifting)** | **2.3–8.6 ms** | Rewrites same-sheet, cross-sheet, and `xl/charts/*.xml` refs |

## Commands

```bash
# Quick AI agent cheat sheet & MCP config
sheetforge agent-guide

# Structural overview + SHA-256 + hidden sheets + named ranges + calcPr + rich objects
sheetforge inspect model.xlsx

# Read range as Markdown, CSV, or JSON (with optional --formulas)
sheetforge read model.xlsx Model!A1:F20 --formulas

# Take a crisp 2x PNG photo of a sheet/range — or every sheet at once
sheetforge photo model.xlsx Model!A1:F20 -o preview.png
sheetforge photo model.xlsx --all-sheets -o ./photos/
sheetforge photo model.xlsx Model!A1:F20 --show-formulas -o formulas.png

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

# Built-in stdio MCP server (13 tools including inline-image `sheet_photo`)
sheetforge mcp
```

## License

Dual-licensed under MIT OR Apache-2.0.
