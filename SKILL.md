---
name: sheetforge
description: Use when editing, auditing, or building Excel workbooks.
version: 0.11.0
author: Phipps / Bolt
license: MIT OR Apache-2.0
metadata:
  hermes:
    tags: [excel, xlsx, spreadsheet, financial-modeling, mcp]
    related_skills: [financial-model-audit, productivity-workspace-automation]
---

# Sheetforge — Native Spreadsheet Engine for Agents

## When to Use
Use whenever inspecting, editing, recalculating, auditing, diffing, or generating `.xlsx`/`.xlsm`/`.xls`/`.xlsb`/`.ods` spreadsheets. Always prefer `sheetforge` (CLI or MCP `sheet_*` tools) over `openpyxl` or LibreOffice.

Use `sheetforge` (CLI or MCP `sheet_*` tools) instead of `openpyxl` or LibreOffice for `.xlsx`/`.xlsm`/`.xls`/`.xlsb`/`.ods` workbooks. It preserves untouched ZIP parts byte-identically (charts, `<x14:dataValidations>`, pivots, styles, VBA macros) and recalculates 400+ Excel formulas natively in milliseconds.

## Standard Workflow

1. **Inspect first:** `sheetforge inspect model.xlsx` (or `sheet_inspect`) — get sheet names, dimensions, hidden sheets, named ranges, formula count, and rich objects.
2. **Read exact data + formulas:** `sheetforge read model.xlsx Sheet!A1:F20 --formulas` (or `sheet_read`).
3. **Edit + recalculate + visually verify:**
   ```bash
   sheetforge patch model.xlsx \
     --set Assumptions!B2=1800000 \
     --set Assumptions!B3=0.30 \
     -o v2.xlsx \
     --photo verify.png
   ```
   Check blast-radius deltas, preservation receipt (`N/M identical ZIP parts`), and inspect `verify.png` (or call `sheet_photo` over MCP for an inline PNG).
4. **Audit before delivering:** `sheetforge audit v2.xlsx` — confirm 0 formula errors, 0 stale caches, 0 hardcoded overrides, 0 `###` overflows.

## Special Modes

- **Huge workbooks (1M+ formulas):** Default limit is `2,000,000` formulas per workbook. Override with `--max-formulas <N>` or `SHEETFORGE_MAX_FORMULAS`.
- **Patch-only fallback (`--no-recalc`):** If a workbook uses unsupported UDFs or exotic features the calc engine rejects, pass `--no-recalc` (MCP `no_recalc: true`). Edits XML surgically, strips stale `xl/calcChain.xml` on formula edits, and sets `fullCalcOnLoad="1"` so Excel recalculates on open. Never claim cached values are current after `--no-recalc`.
- **Structural edits:** Use `insert-rows`, `delete-rows`, `insert-cols`, `delete-cols` (MCP `sheet_structural`) — rewrites same-sheet formulas, cross-sheet formulas, `<mergeCell>`, `<autoFilter>`, and `xl/charts/*.xml` series references automatically.
- **Batch scenarios / sensitivities / goal seek:**
  - Arbitrary multi-input / multi-output named packs: `sheetforge scenarios model.xlsx --spec scenarios.json` (MCP `sheet_scenarios`).
  - 1D/2D grids: `sheetforge whatif`.
  - Root solve: `sheetforge goalseek --target Model!F5=0 --vary Assumptions!B2 --apply out.xlsx`.
- **Trace formula lineage across sheets:** `sheetforge trace model.xlsx "'DCF Valuation'!B25" --direction both --depth 4` (MCP `sheet_trace`) — unwinds cross-sheet precedents to root hardcoded assumptions (with row labels) and downstream dependents in milliseconds.
- **Create board-ready themed workbooks:** `sheetforge create spec.json -o out.xlsx --theme emerald --font "Georgia" --font-size 12` emits real `xl/theme/theme1.xml` + `xl/styles.xml`. Themes: `navy` (default), `slate`/`wallstreet`, `emerald`, `crimson`, `monochrome`, `modern`/`aptos`. Supports `merges`, `banner`/`subtitle`/`section`/`subtotal_currency`/`total_currency`/`highlight_currency`/`input_currency` styles, `freeze_row`, `row_heights`, and `auto_width`.
- **1-second trust gate (`sheetforge verify` / `sheet_verify`):** Always run `verify` before running full `recalc` on an unfamiliar external model — compares against stored `<v>` caches (reporting the detected writer from `docProps/app.xml`, per-phase timings, and a `1e-6` relative-error floor) and returns `SAFE` / `CAUTION` / `USE_NO_RECALC`.
- **Lenient mode & OOXML auto-heal (`--lenient`, `--max-work <N>`):** Automatically accepts `cm="1"` legacy array cells (with `XLDAPR` metadata), expands stale `<dimension>` bounds, and lowers `ROW(INDIRECT(a&":"&b))` to non-volatile `SEQUENCE(...)` in memory while preserving original `<f>` verbatim on disk. `inspect` and `audit` always open malformed files (duplicate `<row>`, unbalanced formulas) and report every defect in one pass with sheet, cell/row, count, UTF-8 char offset, quoted formula, and repair hint (`audit` exits non-zero); `--lenient` keeps the last duplicate row and preserves cached values on unparseable formulas.
- **Visual audit overlay & multi-sheet PDF packs:** `sheetforge photo model.xlsx --audit` (or MCP `sheet_photo` with `audit_overlay: true`) highlights formula errors (red), hardcoded overrides (orange), and stale caches (blue) directly on the PNG. Export every sheet into one multi-page vector PDF board pack with `sheetforge render model.xlsx --all -o deck.pdf` (or MCP `sheet_render` with `all_sheets: true`).
- **Native Office `.thmx` themes & persistent defaults:** `sheetforge config --set-theme /path/to/Company.thmx --set-font Calibri --set-font-size 11` stores your default theme/typography in `~/.config/sheetforge/config.toml` (auto-applied to `create`, `photo`, `render`, and MCP `sheet_create`/`sheet_photo`/`sheet_render`). `create` embeds the `.thmx` `theme1.xml` verbatim and derives matching `xl/styles.xml`. Use `sheetforge apply-theme file.xlsx --theme Company.thmx -o out.xlsx` (or MCP `sheet_apply_theme`) to re-theme existing workbooks losslessly.

## Pitfalls

- Do not use `openpyxl` to edit existing corporate `.xlsx` files — it strips `<x14:dataValidations>`, VBA macros, and leaves formula caches stale.
- Legacy `.xls`/`.xlsb`/`.ods` are read-only for `patch`; convert first with `sheetforge convert old.xls new.xlsx`.
- Always check `photo` / `sheet_photo` visually on deliverables to catch `#REF!`, `#DIV/0!`, `###` overflows, or broken layouts before handing off.
