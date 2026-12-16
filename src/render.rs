use std::collections::{BTreeMap, BTreeSet};
use std::path::Path;

use anyhow::{Context, Result, bail};

use crate::address::{col_to_letters, format_a1};
use crate::format::CellVisualStyle;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CellHighlight {
    InputEdited,
    RecalcChanged,
    AuditOverride,
    AuditCompat,
    AuditStale,
}

#[derive(Debug, Clone)]
pub struct RenderCell {
    pub display: String,
    pub formula: Option<String>,
    pub is_number: bool,
    pub is_error: bool,
    pub overflow_risk: bool,
    pub highlight: Option<CellHighlight>,
    pub visual: CellVisualStyle,
}

#[derive(Debug, Clone, Default)]
pub struct RenderPrefs {
    /// Preferred font family override (e.g. "Helvetica Neue", "Aptos", "Calibri", "Arial", "Georgia")
    pub font_family: Option<String>,
    /// Preferred base font size in px (default 11.5; scales workbook sizes proportionally)
    pub font_size: Option<f64>,
    /// Chrome theme for screenshot canvas/banner: "navy" (default), "light", "dark", "emerald", "crimson", "slate"
    pub theme: Option<String>,
}

#[derive(Debug, Clone)]
pub struct RenderGrid {
    pub title: String,
    pub sheet: String,
    pub start_row: u32,
    pub start_col: u32,
    pub end_row: u32,
    pub end_col: u32,
    pub cells: BTreeMap<(u32, u32), RenderCell>,
    pub col_widths: BTreeMap<u32, f64>,
    pub row_heights: BTreeMap<u32, f64>,
    pub merged_ranges: Vec<(u32, u32, u32, u32)>,
    pub show_formulas: bool,
    pub prefs: RenderPrefs,
}

fn escape_svg(s: &str) -> String {
    s.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

fn truncate_to_chars(s: &str, max_chars: usize) -> String {
    if s.chars().count() <= max_chars {
        return s.to_string();
    }
    if max_chars <= 1 {
        return "…".to_string();
    }
    let mut out: String = s.chars().take(max_chars - 1).collect();
    out.push('…');
    out
}

pub fn render_grid_to_svg(grid: &RenderGrid) -> String {
    let row_header_w: f64 = 52.0;
    let banner_h: f64 = 56.0;
    let col_header_h: f64 = 28.0;
    let row_h: f64 = 26.0;
    let pad: f64 = 16.0;

    let mut formula_count = 0usize;
    let mut error_count = 0usize;
    let mut overflow_count = 0usize;
    for cell in grid.cells.values() {
        if cell.formula.is_some() {
            formula_count += 1;
        }
        if cell.is_error {
            error_count += 1;
        }
        if cell.overflow_risk {
            overflow_count += 1;
        }
    }

    // Build merge lookup: top-left -> (r2, c2) clamped to viewport, and set of covered non-anchor cells
    let mut merge_spans: BTreeMap<(u32, u32), (u32, u32)> = BTreeMap::new();
    let mut merge_covered: BTreeSet<(u32, u32)> = BTreeSet::new();
    for &(mr1, mc1, mr2, mc2) in &grid.merged_ranges {
        if mr2 < grid.start_row || mr1 > grid.end_row || mc2 < grid.start_col || mc1 > grid.end_col {
            continue;
        }
        let cr1 = mr1.max(grid.start_row);
        let cc1 = mc1.max(grid.start_col);
        let cr2 = mr2.min(grid.end_row);
        let cc2 = mc2.min(grid.end_col);
        if cr1 == cr2 && cc1 == cc2 {
            continue;
        }
        merge_spans.insert((cr1, cc1), (cr2, cc2));
        for rr in cr1..=cr2 {
            for cc in cc1..=cc2 {
                if (rr, cc) != (cr1, cc1) {
                    merge_covered.insert((rr, cc));
                }
            }
        }
    }

    // Compute pixel column widths respecting both Excel XML widths and real text lengths
    // (skip horizontally-merged anchor text so a banner across A1:F1 doesn't bloat col A)
    let mut col_px: BTreeMap<u32, f64> = BTreeMap::new();
    for c in grid.start_col..=grid.end_col {
        let mut max_text_px = (col_to_letters(c).len().max(7) as f64) * 7.6 + 20.0;
        for r in grid.start_row..=grid.end_row {
            if let Some(&(_, mc2)) = merge_spans.get(&(r, c))
                && mc2 > c
            {
                continue;
            }
            if merge_covered.contains(&(r, c)) {
                continue;
            }
            if let Some(cell) = grid.cells.get(&(r, c)) {
                let text = if grid.show_formulas {
                    cell.formula.as_deref().unwrap_or(&cell.display)
                } else {
                    &cell.display
                };
                let char_w = if cell.is_number || grid.show_formulas {
                    7.4
                } else if cell.visual.bold {
                    7.6
                } else {
                    6.9
                };
                let needed = (text.chars().count().min(48) as f64) * char_w + 22.0;
                max_text_px = max_text_px.max(needed);
            }
        }
        let px = if let Some(&xl_w) = grid.col_widths.get(&c) {
            let xl_px = (xl_w * 8.0 + 18.0).clamp(64.0, 380.0);
            // Honor Excel width, but expand slightly if non-numeric text would clip badly
            xl_px.max(max_text_px.min(360.0)).clamp(64.0, 380.0)
        } else {
            max_text_px.clamp(74.0, 360.0)
        };
        col_px.insert(c, px);
    }

    let base_font_px = grid.prefs.font_size.unwrap_or(11.5).clamp(8.5, 22.0);
    let font_scale = base_font_px / 11.5;
    let default_row_h: f64 = (row_h * font_scale).clamp(22.0, 48.0);

    // Check if workbook has explicit native styling (fills/borders/bold)
    let has_native_styles = grid.cells.values().any(|c| {
        c.visual.bg_color.is_some()
            || c.visual.fg_color.is_some()
            || c.visual.bold
            || c.visual.border_bottom.is_some()
            || c.visual.border_top.is_some()
    });

    // Compute dynamic per-row heights from Excel <row ht="..."> AND wrapText="1" content
    let mut row_h_px: BTreeMap<u32, f64> = BTreeMap::new();
    for r in grid.start_row..=grid.end_row {
        let mut h = grid
            .row_heights
            .get(&r)
            .map(|&ht_pt| (ht_pt * 1.42 * font_scale).clamp(20.0, 180.0))
            .unwrap_or(default_row_h);

        // Auto-expand rows containing wrapText="1" cells (single-row cells)
        for c in grid.start_col..=grid.end_col {
            if merge_covered.contains(&(r, c)) {
                continue;
            }
            let Some(cell) = grid.cells.get(&(r, c)) else {
                continue;
            };
            if !cell.visual.wrap_text || cell.display.is_empty() {
                continue;
            }
            let (sw, is_multi_row_merge) = if let Some(&(mr2, mc2)) = merge_spans.get(&(r, c)) {
                let w: f64 = (c..=mc2).map(|cc| col_px[&cc]).sum();
                (w, mr2 > r)
            } else {
                (col_px[&c], false)
            };
            if is_multi_row_merge {
                continue;
            }
            let char_px = 6.6 * font_scale;
            let max_c = ((sw - 14.0) / char_px).floor().max(6.0) as usize;
            let n_lines = wrap_text_lines(&cell.display, max_c, 6).len().max(1);
            if n_lines > 1 {
                let needed_h = (n_lines as f64) * (15.0 * font_scale) + 10.0;
                h = h.max(needed_h.min(130.0));
            }
        }
        row_h_px.insert(r, h);
    }

    // Chrome colors by user theme preference (supports built-in names AND real Office .thmx files!)
    let resolved_chrome = crate::theme::resolve_theme(grid.prefs.theme.as_deref());
    let canvas_bg = resolved_chrome.canvas_bg.as_str();
    let banner_bg = resolved_chrome.banner_bg.as_str();
    let banner_title_fg = resolved_chrome.banner_title_fg.as_str();
    let banner_stat_fg = resolved_chrome.banner_stat_fg.as_str();
    let header_bg = resolved_chrome.header_bg.as_str();
    let header_fg = resolved_chrome.header_fg.as_str();

    // Font family stack (honors --font preference, else workbook majority font, else clean system sans)
    let wb_font = {
        let mut counts: BTreeMap<&str, usize> = BTreeMap::new();
        for c in grid.cells.values() {
            if let Some(ref f) = c.visual.font_name {
                let trimmed = f.trim();
                if !trimmed.is_empty() {
                    *counts.entry(trimmed).or_insert(0) += 1;
                }
            }
        }
        counts
            .into_iter()
            .max_by_key(|&(_, n)| n)
            .map(|(f, _)| f)
    };
    let pref_font = grid
        .prefs
        .font_family
        .as_deref()
        .map(|s| s.trim())
        .filter(|s| !s.is_empty())
        .or(wb_font);
    let font_stack = if let Some(pf) = pref_font {
        format!(
            "\"{}\", -apple-system, BlinkMacSystemFont, \"Helvetica Neue\", Arial, sans-serif",
            escape_svg(pf)
        )
    } else {
        "-apple-system, BlinkMacSystemFont, \"SF Pro Text\", \"Helvetica Neue\", Arial, sans-serif".to_string()
    };

    let grid_w: f64 = row_header_w + col_px.values().sum::<f64>();
    let grid_h: f64 = col_header_h + row_h_px.values().sum::<f64>();

    let total_w = (grid_w + pad * 2.0).ceil();
    let total_h = (banner_h + grid_h + pad * 2.0 + 18.0).ceil();

    let range_label = format!(
        "{}!{}:{}",
        grid.sheet,
        format_a1(grid.start_row, grid.start_col),
        format_a1(grid.end_row, grid.end_col)
    );

    let mut svg = String::with_capacity(16 * 1024);
    svg.push_str(&format!(
        r##"<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" viewBox="0 0 {w} {h}">
<defs>
  <style>
    .font {{ font-family: {font_stack}; }}
    .mono {{ font-family: "SF Mono", Menlo, Monaco, Consolas, monospace; }}
  </style>
</defs>
<rect x="0" y="0" width="{w}" height="{h}" fill="{canvas_bg}"/>
"##,
        w = total_w,
        h = total_h
    ));

    // Top summary banner (2-line layout so title and stats never collide on narrow sheets)
    svg.push_str(&format!(
        r##"<rect x="{pad}" y="{pad}" width="{grid_w}" height="{banner_h}" rx="8" fill="{banner_bg}"/>
<text x="{tx}" y="{ty1}" class="font" font-size="13.5" font-weight="700" fill="{banner_title_fg}">{title}</text>
<text x="{tx}" y="{ty2}" class="mono" font-size="11" fill="{banner_stat_fg}">{stats}</text>
"##,
        tx = pad + 14.0,
        ty1 = pad + 23.0,
        ty2 = pad + 43.0,
        title = escape_svg(&format!("{}  ·  {}", grid.title, range_label)),
        stats = escape_svg(&format!(
            "formulas: {}  |  errors: {}  |  overflow: {}  ·  sheetforge",
            formula_count, error_count, overflow_count
        )),
    ));

    let origin_x = pad;
    let origin_y = pad + banner_h + 10.0;

    // Outer table border & background
    svg.push_str(&format!(
        r##"<rect x="{origin_x}" y="{origin_y}" width="{grid_w}" height="{grid_h}" fill="#ffffff" stroke="#cbd5e1" stroke-width="1"/>
"##
    ));

    // Corner header cell
    svg.push_str(&format!(
        r##"<rect x="{origin_x}" y="{origin_y}" width="{row_header_w}" height="{col_header_h}" fill="{header_bg}" stroke="#cbd5e1" stroke-width="1"/>
"##
    ));

    // Column headers (A, B, C...)
    let mut x = origin_x + row_header_w;
    for c in grid.start_col..=grid.end_col {
        let w = col_px[&c];
        let label = col_to_letters(c);
        svg.push_str(&format!(
            r##"<rect x="{x:.1}" y="{origin_y:.1}" width="{w:.1}" height="{col_header_h:.1}" fill="{header_bg}" stroke="#cbd5e1" stroke-width="1"/>
<text x="{cx:.1}" y="{cy:.1}" class="mono" font-size="11" font-weight="700" fill="{header_fg}" text-anchor="middle">{label}</text>
"##,
            cx = x + w / 2.0,
            cy = origin_y + 18.0
        ));
        x += w;
    }

    // Precompute column X and row Y offsets for exact merged-cell geometry
    let mut col_x: BTreeMap<u32, f64> = BTreeMap::new();
    {
        let mut cur_x = origin_x + row_header_w;
        for c in grid.start_col..=grid.end_col {
            col_x.insert(c, cur_x);
            cur_x += col_px[&c];
        }
    }
    let mut row_y: BTreeMap<u32, f64> = BTreeMap::new();
    {
        let mut cur_y = origin_y + col_header_h;
        for r in grid.start_row..=grid.end_row {
            row_y.insert(r, cur_y);
            cur_y += row_h_px[&r];
        }
    }

    let mut border_overlay = String::new();
    let mut text_overlay = String::new();

    for (idx, r) in (grid.start_row..=grid.end_row).enumerate() {
        let y = row_y[&r];
        let cur_row_h = row_h_px[&r];
        let is_header_row = !has_native_styles && r == grid.start_row && idx == 0;

        // Row number header
        svg.push_str(&format!(
            r##"<rect x="{origin_x:.1}" y="{y:.1}" width="{row_header_w:.1}" height="{cur_row_h:.1}" fill="#f1f5f9" stroke="#cbd5e1" stroke-width="1"/>
<text x="{rx:.1}" y="{ry:.1}" class="mono" font-size="10.5" fill="#64748b" text-anchor="middle">{r}</text>
"##,
            rx = origin_x + row_header_w / 2.0,
            ry = y + cur_row_h / 2.0 + 4.0,
        ));

        for c in grid.start_col..=grid.end_col {
            if merge_covered.contains(&(r, c)) {
                continue;
            }
            let cx = col_x[&c];
            let (span_w, span_h, is_merged) = if let Some(&(mr2, mc2)) = merge_spans.get(&(r, c)) {
                let sw: f64 = (c..=mc2).map(|cc| col_px[&cc]).sum();
                let sh: f64 = (r..=mr2).map(|rr| row_h_px[&rr]).sum();
                (sw, sh, true)
            } else {
                (col_px[&c], cur_row_h, false)
            };

            let cell = grid.cells.get(&(r, c));
            let native_bg = cell.and_then(|cl| cl.visual.bg_color.as_deref());

            let (bg, diagnostic_override): (&str, bool) = match cell {
                Some(cell) if cell.is_error => ("#fee2e2", true),
                Some(cell) if cell.highlight == Some(CellHighlight::InputEdited) => ("#dcfce7", true),
                Some(cell) if cell.highlight == Some(CellHighlight::RecalcChanged) => ("#fef9c3", true),
                Some(cell) if cell.highlight == Some(CellHighlight::AuditOverride) => ("#ffedd5", true),
                Some(cell) if cell.highlight == Some(CellHighlight::AuditCompat) => ("#f3e8ff", true),
                Some(cell) if cell.highlight == Some(CellHighlight::AuditStale) => ("#dbeafe", true),
                Some(cell) if cell.overflow_risk => ("#fef3c7", true),
                _ if native_bg.is_some() => (native_bg.unwrap(), false),
                _ if is_header_row => ("#eff6ff", false),
                _ if !has_native_styles && idx % 2 == 1 => ("#f8fafc", false),
                _ => ("#ffffff", false),
            };

            svg.push_str(&format!(
                r##"<rect x="{cx:.1}" y="{y:.1}" width="{span_w:.1}" height="{span_h:.1}" fill="{bg}" stroke="#e2e8f0" stroke-width="1"/>
"##
            ));

            // Crisp left accent stripe for audit overlays so findings stand out immediately
            if let Some(hl) = cell.and_then(|cl| cl.highlight) {
                let stripe = match hl {
                    CellHighlight::AuditOverride => Some("#ea580c"),
                    CellHighlight::AuditCompat => Some("#9333ea"),
                    CellHighlight::AuditStale => Some("#2563eb"),
                    CellHighlight::InputEdited => Some("#16a34a"),
                    CellHighlight::RecalcChanged => Some("#ca8a04"),
                };
                if let Some(color) = stripe {
                    svg.push_str(&format!(
                        r##"<rect x="{cx:.1}" y="{y:.1}" width="3.5" height="{span_h:.1}" fill="{color}"/>
"##
                    ));
                }
            }

            if let Some(cell) = cell {
                // Collect native workbook borders to draw in a dedicated top pass (never covered by adjacent cell fills)
                draw_cell_borders(&mut border_overlay, cx, y, span_w, span_h, &cell.visual);

                // Blue corner triangle indicates live formula cell
                if cell.formula.is_some() {
                    let tx1 = cx + span_w - 7.0;
                    let tx2 = cx + span_w;
                    let ty1 = y;
                    let ty2 = y + 7.0;
                    svg.push_str(&format!(
                        r##"<polygon points="{tx1:.1},{ty1:.1} {tx2:.1},{ty1:.1} {tx2:.1},{ty2:.1}" fill="#2563eb"/>
"##
                    ));
                }

                let raw_text = if grid.show_formulas {
                    cell.formula.as_deref().unwrap_or(&cell.display)
                } else if cell.overflow_risk && cell.is_number {
                    "###"
                } else {
                    &cell.display
                };

                if !raw_text.is_empty() {
                    let fill: &str = if cell.is_error {
                        "#b91c1c"
                    } else if cell.overflow_risk {
                        "#b45309"
                    } else if cell.formula.is_some() && grid.show_formulas {
                        if is_dark_hex(bg) { "#93c5fd" } else { "#1d4ed8" }
                    } else if !diagnostic_override {
                        if let Some(ref fg) = cell.visual.fg_color {
                            // Guard against white-on-white or dark-on-dark unreadable combos
                            if is_dark_hex(bg) && is_dark_hex(fg) {
                                "#ffffff"
                            } else if !is_dark_hex(bg) && is_very_light_hex(fg) {
                                "#0f172a"
                            } else {
                                fg.as_str()
                            }
                        } else if is_dark_hex(bg) {
                            "#ffffff"
                        } else if is_header_row {
                            "#0f172a"
                        } else {
                            "#1e293b"
                        }
                    } else {
                        "#0f172a"
                    };

                    let weight = if cell.visual.bold || is_header_row || cell.is_error {
                        "700"
                    } else {
                        "400"
                    };
                    let font_style = if cell.visual.italic { "italic" } else { "normal" };

                    // Respect workbook horizontal alignment; default numbers right, text left
                    let align = cell.visual.align.as_deref().unwrap_or_else(|| {
                        if cell.is_number && !grid.show_formulas {
                            "right"
                        } else {
                            "left"
                        }
                    });

                    let cls = if (cell.is_number && !grid.show_formulas) || grid.show_formulas {
                        "mono"
                    } else {
                        "font"
                    };

                    let cell_font_px = match cell.visual.font_size_pt {
                        Some(pt) if (7.0..=24.0).contains(&pt) => {
                            (base_font_px * (pt / 11.0)).clamp(9.0, 20.0)
                        }
                        _ => base_font_px,
                    };
                    let char_px = (if cell.is_number || grid.show_formulas { 7.1 } else { 6.8 })
                        * (cell_font_px / 11.5);

                    // Excel text spillover: left-aligned non-numeric text spills across immediately
                    // adjacent empty cells on the same row instead of truncating into whitespace.
                    let mut text_avail_w = span_w;
                    let mut spilled = false;
                    if align == "left" && !cell.is_number && !grid.show_formulas && !is_merged {
                        let needed_w = (raw_text.chars().count() as f64) * char_px + 18.0;
                        if needed_w > text_avail_w {
                            let mut next_c = c + 1;
                            while next_c <= grid.end_col && text_avail_w < needed_w {
                                if merge_covered.contains(&(r, next_c))
                                    || merge_spans.contains_key(&(r, next_c))
                                {
                                    break;
                                }
                                let neighbor_has_text = grid
                                    .cells
                                    .get(&(r, next_c))
                                    .map(|nc| !nc.display.is_empty() || nc.formula.is_some())
                                    .unwrap_or(false);
                                if neighbor_has_text {
                                    break;
                                }
                                text_avail_w += col_px[&next_c];
                                spilled = true;
                                next_c += 1;
                            }
                        }
                    }
                    let max_chars = ((text_avail_w - 14.0) / char_px).floor().max(3.0) as usize;
                    let (text_x, anchor) = match align {
                        "right" => (cx + span_w - 8.0, "end"),
                        "center" => (cx + span_w / 2.0, "middle"),
                        _ => (cx + 8.0, "start"),
                    };

                    let target_buf = if spilled { &mut text_overlay } else { &mut svg };

                    // Multi-line word wrap inside tall merged boxes OR cells with wrapText="1"
                    let should_wrap = ((is_merged && span_h >= default_row_h * 1.7)
                        || (cell.visual.wrap_text && span_h >= default_row_h * 1.35))
                        && raw_text.chars().count() > max_chars;

                    if should_wrap {
                        let line_h = (cell_font_px * 1.32).max(13.5);
                        let max_lines = ((span_h - 8.0) / line_h).floor().max(1.0) as usize;
                        let lines = wrap_text_lines(raw_text, max_chars, max_lines);
                        let block_h = (lines.len() as f64) * line_h;
                        let start_y = y + ((span_h - block_h) / 2.0).max(4.0) + cell_font_px * 0.95;
                        for (li, line) in lines.iter().enumerate() {
                            let ly = start_y + (li as f64) * line_h;
                            target_buf.push_str(&format!(
                                r##"<text x="{text_x:.1}" y="{ly:.1}" class="{cls}" font-size="{fs:.1}" font-weight="{weight}" font-style="{font_style}" fill="{fill}" text-anchor="{anchor}">{txt}</text>
"##,
                                fs = (cell_font_px * 0.96).max(9.0),
                                txt = escape_svg(line)
                            ));
                        }
                    } else {
                        let text = truncate_to_chars(raw_text, max_chars);
                        let ty = y + span_h / 2.0 + cell_font_px * 0.36;
                        target_buf.push_str(&format!(
                            r##"<text x="{text_x:.1}" y="{ty:.1}" class="{cls}" font-size="{cell_font_px:.1}" font-weight="{weight}" font-style="{font_style}" fill="{fill}" text-anchor="{anchor}">{txt}</text>
"##,
                            txt = escape_svg(&text)
                        ));
                    }
                }
            }
        }
    }

    // Paint explicit cell borders and spilled text above all cell fills/gridlines
    svg.push_str(&border_overlay);
    svg.push_str(&text_overlay);

    // Legend footer
    let fy = origin_y + grid_h + 15.0;
    svg.push_str(&format!(
        r##"<text x="{origin_x:.1}" y="{fy:.1}" class="font" font-size="10" fill="#64748b">Blue corner = formula  ·  Green = edited input  ·  Yellow = recalculated  ·  Red = error  ·  ### = overflow</text>
</svg>
"##
    ));

    svg
}

fn draw_cell_borders(
    svg: &mut String,
    x: f64,
    y: f64,
    w: f64,
    h: f64,
    v: &CellVisualStyle,
) {
    let x2 = x + w;
    let y2 = y + h;
    if let Some(ref st) = v.border_top {
        let sw = border_stroke_width(st);
        svg.push_str(&format!(
            r##"<line x1="{x:.1}" y1="{y:.1}" x2="{x2:.1}" y2="{y:.1}" stroke="#334155" stroke-width="{sw}"/>
"##
        ));
    }
    if let Some(ref st) = v.border_bottom {
        if st.eq_ignore_ascii_case("double") {
            let y_inner = y2 - 2.6;
            let y_outer = y2 - 0.5;
            svg.push_str(&format!(
                r##"<line x1="{x:.1}" y1="{y_inner:.1}" x2="{x2:.1}" y2="{y_inner:.1}" stroke="#0f172a" stroke-width="1.0"/>
<line x1="{x:.1}" y1="{y_outer:.1}" x2="{x2:.1}" y2="{y_outer:.1}" stroke="#0f172a" stroke-width="1.0"/>
"##
            ));
        } else {
            let sw = border_stroke_width(st);
            svg.push_str(&format!(
                r##"<line x1="{x:.1}" y1="{y2:.1}" x2="{x2:.1}" y2="{y2:.1}" stroke="#334155" stroke-width="{sw}"/>
"##
            ));
        }
    }
    if let Some(ref st) = v.border_left {
        let sw = border_stroke_width(st);
        svg.push_str(&format!(
            r##"<line x1="{x:.1}" y1="{y:.1}" x2="{x:.1}" y2="{y2:.1}" stroke="#334155" stroke-width="{sw}"/>
"##
        ));
    }
    if let Some(ref st) = v.border_right {
        let sw = border_stroke_width(st);
        svg.push_str(&format!(
            r##"<line x1="{x2:.1}" y1="{y:.1}" x2="{x2:.1}" y2="{y2:.1}" stroke="#334155" stroke-width="{sw}"/>
"##
        ));
    }
}

fn border_stroke_width(style: &str) -> &'static str {
    match style {
        "thick" => "2.2",
        "medium" | "mediumDashed" => "1.6",
        _ => "1.0",
    }
}

fn parse_hex_rgb(hex: &str) -> Option<(u8, u8, u8)> {
    let h = hex.trim_start_matches('#');
    if h.len() != 6 {
        return None;
    }
    let r = u8::from_str_radix(&h[0..2], 16).ok()?;
    let g = u8::from_str_radix(&h[2..4], 16).ok()?;
    let b = u8::from_str_radix(&h[4..6], 16).ok()?;
    Some((r, g, b))
}

fn is_dark_hex(hex: &str) -> bool {
    if let Some((r, g, b)) = parse_hex_rgb(hex) {
        let lum = 0.299 * (r as f64) + 0.587 * (g as f64) + 0.114 * (b as f64);
        lum < 128.0
    } else {
        false
    }
}

fn is_very_light_hex(hex: &str) -> bool {
    if let Some((r, g, b)) = parse_hex_rgb(hex) {
        let lum = 0.299 * (r as f64) + 0.587 * (g as f64) + 0.114 * (b as f64);
        lum > 235.0
    } else {
        false
    }
}

fn load_fast_usvg_options(extra_font: Option<&str>) -> resvg::usvg::Options<'static> {
    let mut opt = resvg::usvg::Options::default();
    let db = opt.fontdb_mut();

    // Fast path: load core sans + mono fonts (<1 ms vs ~50-100 ms full system scan)
    let candidates = [
        "/System/Library/Fonts/HelveticaNeue.ttc",
        "/System/Library/Fonts/Helvetica.ttc",
        "/System/Library/Fonts/Menlo.ttc",
        "/System/Library/Fonts/Avenir.ttc",
        "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
        "/System/Library/Fonts/Supplemental/Georgia.ttf",
        "/System/Library/Fonts/Supplemental/Georgia Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSansMono-Bold.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationMono-Regular.ttf",
        "C:\\Windows\\Fonts\\segoeui.ttf",
        "C:\\Windows\\Fonts\\segoeuib.ttf",
        "C:\\Windows\\Fonts\\calibri.ttf",
        "C:\\Windows\\Fonts\\calibrib.ttf",
        "C:\\Windows\\Fonts\\arial.ttf",
        "C:\\Windows\\Fonts\\arialbd.ttf",
        "C:\\Windows\\Fonts\\consola.ttf",
    ];
    let mut loaded = 0usize;
    for path in candidates {
        if Path::new(path).exists() && db.load_font_file(path).is_ok() {
            loaded += 1;
        }
    }
    // If user explicitly requested a custom font not in core fast-load set, load system fonts so it renders accurately
    let needs_full_scan = extra_font.is_some_and(|f| {
        let low = f.to_ascii_lowercase();
        !matches!(
            low.as_str(),
            "helvetica" | "helvetica neue" | "arial" | "georgia" | "avenir" | "menlo" | "segoe ui" | "calibri" | ""
        )
    });
    if loaded == 0 || needs_full_scan {
        db.load_system_fonts();
    } else {
        db.set_sans_serif_family("Helvetica Neue");
        db.set_monospace_family("Menlo");
    }
    opt
}

fn wrap_text_lines(text: &str, max_chars: usize, max_lines: usize) -> Vec<String> {
    if max_lines == 0 || max_chars == 0 {
        return Vec::new();
    }
    let mut lines: Vec<String> = Vec::new();
    let mut cur = String::new();
    for word in text.split_whitespace() {
        let wlen = word.chars().count();
        let clen = cur.chars().count();
        if clen == 0 {
            cur.push_str(word);
        } else if clen + 1 + wlen <= max_chars {
            cur.push(' ');
            cur.push_str(word);
        } else {
            lines.push(std::mem::take(&mut cur));
            if lines.len() >= max_lines {
                if let Some(last) = lines.last_mut() {
                    *last = truncate_to_chars(&format!("{last} …"), max_chars);
                }
                return lines;
            }
            cur.push_str(word);
        }
    }
    if !cur.is_empty() && lines.len() < max_lines {
        lines.push(truncate_to_chars(&cur, max_chars));
    }
    lines
}

pub fn render_grid_to_png_bytes(grid: &RenderGrid) -> Result<Vec<u8>> {
    let svg = render_grid_to_svg(grid);
    let opt = load_fast_usvg_options(grid.prefs.font_family.as_deref());
    let tree = resvg::usvg::Tree::from_str(&svg, &opt)
        .context("failed to parse generated SVG for PNG rasterization")?;
    let scale = 2.0_f32;
    let size = tree.size();
    let width = (size.width() * scale).ceil() as u32;
    let height = (size.height() * scale).ceil() as u32;
    let mut pixmap = resvg::tiny_skia::Pixmap::new(width, height)
        .ok_or_else(|| anyhow::anyhow!("failed to allocate PNG pixel buffer ({width}x{height})"))?;
    resvg::render(
        &tree,
        resvg::tiny_skia::Transform::from_scale(scale, scale),
        &mut pixmap.as_mut(),
    );
    pixmap
        .encode_png()
        .context("failed to encode PNG bytes")
}

pub fn write_render_output(grid: &RenderGrid, out_path: &Path) -> Result<String> {
    let ext = out_path
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("")
        .to_ascii_lowercase();

    match ext.as_str() {
        "svg" => {
            let svg = render_grid_to_svg(grid);
            std::fs::write(out_path, svg.as_bytes())
                .with_context(|| format!("failed to write SVG to {}", out_path.display()))?;
            Ok("svg".to_string())
        }
        "png" => {
            let bytes = render_grid_to_png_bytes(grid)?;
            std::fs::write(out_path, &bytes)
                .with_context(|| format!("failed to write PNG to {}", out_path.display()))?;
            Ok("png".to_string())
        }
        "pdf" => {
            let svg = render_grid_to_svg(grid);
            let opt = load_fast_usvg_options(grid.prefs.font_family.as_deref());
            let tree = resvg::usvg::Tree::from_str(&svg, &opt)
                .context("failed to parse generated SVG for PDF export")?;
            let pdf_bytes = svg2pdf::to_pdf(
                &tree,
                svg2pdf::ConversionOptions::default(),
                svg2pdf::PageOptions::default(),
            )
            .map_err(|e| anyhow::anyhow!("PDF conversion failed: {e}"))?;
            std::fs::write(out_path, pdf_bytes)
                .with_context(|| format!("failed to write PDF to {}", out_path.display()))?;
            Ok("pdf".to_string())
        }
        other => bail!("unsupported render format '.{other}': use .png, .pdf, or .svg"),
    }
}

/// Stitch multiple rendered sheet grids into a single crisp multi-page vector PDF board pack.
/// Each page is auto-sized to its worksheet's exact vector dimensions (zero rasterization).
pub fn write_multipage_pdf(grids: &[RenderGrid], out_path: &Path) -> Result<usize> {
    use pdf_writer::{Content, Finish, Name, Pdf, Rect, Ref};
    use std::collections::HashMap;

    if grids.is_empty() {
        bail!("cannot write multi-page PDF with 0 sheets");
    }

    let mut alloc = Ref::new(1);
    let catalog_id = alloc.bump();
    let page_tree_id = alloc.bump();

    let mut page_ids = Vec::with_capacity(grids.len());
    let mut page_records = Vec::with_capacity(grids.len());

    // Load font DB once across all sheets for blazing multi-sheet export speed
    let extra_font = grids.first().and_then(|g| g.prefs.font_family.as_deref());
    let opt = load_fast_usvg_options(extra_font);

    for grid in grids {
        let svg = render_grid_to_svg(grid);
        let tree = resvg::usvg::Tree::from_str(&svg, &opt)
            .with_context(|| format!("failed to parse SVG for sheet '{}'", grid.sheet))?;
        let size = tree.size();
        // Convert SVG CSS px (96 dpi) -> PDF pt (72 pt/in)
        let w_pt = (size.width() * 0.75).max(72.0);
        let h_pt = (size.height() * 0.75).max(72.0);

        let (svg_chunk, raw_svg_id) =
            svg2pdf::to_chunk(&tree, svg2pdf::ConversionOptions::default())
                .map_err(|e| anyhow::anyhow!("PDF chunk failed for '{}': {e}", grid.sheet))?;

        let mut id_map = HashMap::new();
        let renumbered = svg_chunk.renumber(|old| *id_map.entry(old).or_insert_with(|| alloc.bump()));
        let svg_id = *id_map
            .get(&raw_svg_id)
            .ok_or_else(|| anyhow::anyhow!("missing renumbered XObject ref"))?;

        let page_id = alloc.bump();
        let content_id = alloc.bump();
        page_ids.push(page_id);
        page_records.push((page_id, content_id, svg_id, w_pt, h_pt, renumbered));
    }

    let mut pdf = Pdf::new();
    pdf.catalog(catalog_id).pages(page_tree_id);
    pdf.pages(page_tree_id)
        .kids(page_ids.iter().copied())
        .count(page_ids.len() as i32);

    let xobj_name = Name(b"S1");
    for (page_id, content_id, svg_id, w_pt, h_pt, chunk) in page_records {
        let mut page = pdf.page(page_id);
        page.media_box(Rect::new(0.0, 0.0, w_pt, h_pt));
        page.parent(page_tree_id);
        page.contents(content_id);
        let mut resources = page.resources();
        resources.x_objects().pair(xobj_name, svg_id);
        resources.finish();
        page.finish();

        let mut content = Content::new();
        content
            .transform([w_pt, 0.0, 0.0, h_pt, 0.0, 0.0])
            .x_object(xobj_name);
        pdf.stream(content_id, &content.finish());
        pdf.extend(&chunk);
    }

    std::fs::write(out_path, pdf.finish())
        .with_context(|| format!("failed to write multi-page PDF to {}", out_path.display()))?;
    Ok(grids.len())
}
