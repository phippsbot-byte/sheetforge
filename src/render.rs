use std::collections::{BTreeMap, BTreeSet};
use std::path::Path;

use anyhow::{Context, Result, bail};

use crate::address::{col_to_letters, format_a1};
use crate::format::CellVisualStyle;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CellHighlight {
    InputEdited,
    RecalcChanged,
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
    pub merged_ranges: Vec<(u32, u32, u32, u32)>,
    pub show_formulas: bool,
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

    // Check if workbook has explicit native styling (fills/borders/bold)
    let has_native_styles = grid.cells.values().any(|c| {
        c.visual.bg_color.is_some()
            || c.visual.fg_color.is_some()
            || c.visual.bold
            || c.visual.border_bottom.is_some()
            || c.visual.border_top.is_some()
    });

    let grid_w: f64 = row_header_w + col_px.values().sum::<f64>();
    let n_rows = (grid.end_row.saturating_sub(grid.start_row) + 1) as f64;
    let grid_h: f64 = col_header_h + n_rows * row_h;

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
    .font {{ font-family: -apple-system, BlinkMacSystemFont, "SF Pro Text", "Helvetica Neue", Arial, sans-serif; }}
    .mono {{ font-family: "SF Mono", Menlo, Monaco, Consolas, monospace; }}
  </style>
</defs>
<rect x="0" y="0" width="{w}" height="{h}" fill="#f8fafc"/>
"##,
        w = total_w,
        h = total_h
    ));

    // Top summary banner (2-line layout so title and stats never collide on narrow sheets)
    svg.push_str(&format!(
        r##"<rect x="{pad}" y="{pad}" width="{grid_w}" height="{banner_h}" rx="8" fill="#0f172a"/>
<text x="{tx}" y="{ty1}" class="font" font-size="13.5" font-weight="700" fill="#f8fafc">{title}</text>
<text x="{tx}" y="{ty2}" class="mono" font-size="11" fill="#94a3b8">{stats}</text>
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
        r##"<rect x="{origin_x}" y="{origin_y}" width="{row_header_w}" height="{col_header_h}" fill="#e2e8f0" stroke="#cbd5e1" stroke-width="1"/>
"##
    ));

    // Column headers (A, B, C...)
    let mut x = origin_x + row_header_w;
    for c in grid.start_col..=grid.end_col {
        let w = col_px[&c];
        let label = col_to_letters(c);
        svg.push_str(&format!(
            r##"<rect x="{x:.1}" y="{origin_y:.1}" width="{w:.1}" height="{col_header_h:.1}" fill="#e2e8f0" stroke="#cbd5e1" stroke-width="1"/>
<text x="{cx:.1}" y="{cy:.1}" class="mono" font-size="11" font-weight="700" fill="#334155" text-anchor="middle">{label}</text>
"##,
            cx = x + w / 2.0,
            cy = origin_y + 18.0
        ));
        x += w;
    }

    // Rows — precompute column X offsets for exact merged-cell geometry
    let mut col_x: BTreeMap<u32, f64> = BTreeMap::new();
    {
        let mut cur_x = origin_x + row_header_w;
        for c in grid.start_col..=grid.end_col {
            col_x.insert(c, cur_x);
            cur_x += col_px[&c];
        }
    }

    let mut border_overlay = String::new();
    let mut text_overlay = String::new();

    for (idx, r) in (grid.start_row..=grid.end_row).enumerate() {
        let y = origin_y + col_header_h + (idx as f64) * row_h;
        let is_header_row = !has_native_styles && r == grid.start_row && idx == 0;

        // Row number header
        svg.push_str(&format!(
            r##"<rect x="{origin_x:.1}" y="{y:.1}" width="{row_header_w:.1}" height="{row_h:.1}" fill="#f1f5f9" stroke="#cbd5e1" stroke-width="1"/>
<text x="{rx:.1}" y="{ry:.1}" class="mono" font-size="10.5" fill="#64748b" text-anchor="middle">{r}</text>
"##,
            rx = origin_x + row_header_w / 2.0,
            ry = y + 17.0,
        ));

        for c in grid.start_col..=grid.end_col {
            if merge_covered.contains(&(r, c)) {
                continue;
            }
            let cx = col_x[&c];
            let (span_w, span_h, is_merged) = if let Some(&(mr2, mc2)) = merge_spans.get(&(r, c)) {
                let sw: f64 = (c..=mc2).map(|cc| col_px[&cc]).sum();
                let sh: f64 = ((mr2 - r + 1) as f64) * row_h;
                (sw, sh, true)
            } else {
                (col_px[&c], row_h, false)
            };

            let cell = grid.cells.get(&(r, c));
            let native_bg = cell.and_then(|cl| cl.visual.bg_color.as_deref());

            let (bg, diagnostic_override): (&str, bool) = match cell {
                Some(cell) if cell.is_error => ("#fee2e2", true),
                Some(cell) if cell.highlight == Some(CellHighlight::InputEdited) => ("#dcfce7", true),
                Some(cell) if cell.highlight == Some(CellHighlight::RecalcChanged) => ("#fef9c3", true),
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

                    // Excel text spillover: left-aligned non-numeric text spills across immediately
                    // adjacent empty cells on the same row instead of truncating into whitespace.
                    let mut text_avail_w = span_w;
                    let mut spilled = false;
                    if align == "left" && !cell.is_number && !grid.show_formulas && !is_merged {
                        let char_px = 6.6;
                        let needed_w = (raw_text.chars().count() as f64) * char_px + 16.0;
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

                    let char_px = if cell.is_number || grid.show_formulas { 7.1 } else { 6.6 };
                    let max_chars = ((text_avail_w - 14.0) / char_px).floor().max(3.0) as usize;
                    let (text_x, anchor) = match align {
                        "right" => (cx + span_w - 8.0, "end"),
                        "center" => (cx + span_w / 2.0, "middle"),
                        _ => (cx + 8.0, "start"),
                    };

                    let target_buf = if spilled { &mut text_overlay } else { &mut svg };

                    // Multi-line word wrap inside tall merged callout boxes (2+ rows high)
                    if is_merged && span_h >= row_h * 1.8 && raw_text.chars().count() > max_chars {
                        let max_lines = ((span_h - 10.0) / 15.0).floor().max(1.0) as usize;
                        let lines = wrap_text_lines(raw_text, max_chars, max_lines);
                        let block_h = (lines.len() as f64) * 15.0;
                        let start_y = y + ((span_h - block_h) / 2.0).max(4.0) + 11.5;
                        for (li, line) in lines.iter().enumerate() {
                            let ly = start_y + (li as f64) * 15.0;
                            target_buf.push_str(&format!(
                                r##"<text x="{text_x:.1}" y="{ly:.1}" class="{cls}" font-size="11.0" font-weight="{weight}" font-style="{font_style}" fill="{fill}" text-anchor="{anchor}">{txt}</text>
"##,
                                txt = escape_svg(line)
                            ));
                        }
                    } else {
                        let text = truncate_to_chars(raw_text, max_chars);
                        let ty = y + span_h / 2.0 + 4.5;
                        target_buf.push_str(&format!(
                            r##"<text x="{text_x:.1}" y="{ty:.1}" class="{cls}" font-size="11.5" font-weight="{weight}" font-style="{font_style}" fill="{fill}" text-anchor="{anchor}">{txt}</text>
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

fn load_fast_usvg_options() -> resvg::usvg::Options<'static> {
    let mut opt = resvg::usvg::Options::default();
    let db = opt.fontdb_mut();

    // Fast path: load only core sans + mono system fonts (<1 ms vs ~50-100 ms full system scan)
    let candidates = [
        "/System/Library/Fonts/HelveticaNeue.ttc",
        "/System/Library/Fonts/Helvetica.ttc",
        "/System/Library/Fonts/Menlo.ttc",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSansMono-Bold.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationMono-Regular.ttf",
    ];
    let mut loaded = 0usize;
    for path in candidates {
        if Path::new(path).exists() && db.load_font_file(path).is_ok() {
            loaded += 1;
        }
    }
    if loaded == 0 {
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
    let opt = load_fast_usvg_options();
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
            let opt = load_fast_usvg_options();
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
