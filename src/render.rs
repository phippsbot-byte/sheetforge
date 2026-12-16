use std::collections::BTreeMap;
use std::path::Path;

use anyhow::{Context, Result, bail};

use crate::address::{col_to_letters, format_a1};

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

    // Compute pixel column widths based on XML col widths and cell text lengths
    let mut col_px: BTreeMap<u32, f64> = BTreeMap::new();
    for c in grid.start_col..=grid.end_col {
        let mut max_chars = col_to_letters(c).len().max(7);
        for r in grid.start_row..=grid.end_row {
            if let Some(cell) = grid.cells.get(&(r, c)) {
                let text = if grid.show_formulas {
                    cell.formula.as_deref().unwrap_or(&cell.display)
                } else {
                    &cell.display
                };
                max_chars = max_chars.max(text.chars().count().min(36));
            }
        }
        let px = if let Some(&xl_w) = grid.col_widths.get(&c) {
            (xl_w * 7.8 + 16.0).clamp(64.0, 320.0)
        } else {
            (max_chars as f64 * 7.6 + 20.0).clamp(72.0, 290.0)
        };
        col_px.insert(c, px);
    }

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

    // Rows
    for (idx, r) in (grid.start_row..=grid.end_row).enumerate() {
        let y = origin_y + col_header_h + (idx as f64) * row_h;
        let is_header_row = r == grid.start_row && idx == 0;

        // Row number header
        svg.push_str(&format!(
            r##"<rect x="{origin_x:.1}" y="{y:.1}" width="{row_header_w:.1}" height="{row_h:.1}" fill="#f1f5f9" stroke="#cbd5e1" stroke-width="1"/>
<text x="{rx:.1}" y="{ry:.1}" class="mono" font-size="10.5" fill="#64748b" text-anchor="middle">{r}</text>
"##,
            rx = origin_x + row_header_w / 2.0,
            ry = y + 17.0,
        ));

        let mut cx = origin_x + row_header_w;
        for c in grid.start_col..=grid.end_col {
            let w = col_px[&c];
            let cell = grid.cells.get(&(r, c));

            let bg = match cell {
                Some(cell) if cell.is_error => "#fee2e2",
                Some(cell) if cell.highlight == Some(CellHighlight::InputEdited) => "#dcfce7",
                Some(cell) if cell.highlight == Some(CellHighlight::RecalcChanged) => "#fef9c3",
                Some(cell) if cell.overflow_risk => "#fef3c7",
                _ if is_header_row => "#eff6ff",
                _ if idx % 2 == 1 => "#f8fafc",
                _ => "#ffffff",
            };

            svg.push_str(&format!(
                r##"<rect x="{cx:.1}" y="{y:.1}" width="{w:.1}" height="{row_h:.1}" fill="{bg}" stroke="#e2e8f0" stroke-width="1"/>
"##
            ));

            if let Some(cell) = cell {
                // Blue corner triangle indicates live formula cell
                if cell.formula.is_some() {
                    let tx1 = cx + w - 7.0;
                    let tx2 = cx + w;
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

                let max_chars = ((w - 14.0) / 7.1).floor().max(3.0) as usize;
                let text = truncate_to_chars(raw_text, max_chars);

                let fill = if cell.is_error {
                    "#b91c1c"
                } else if cell.overflow_risk {
                    "#b45309"
                } else if is_header_row {
                    "#0f172a"
                } else if cell.formula.is_some() && grid.show_formulas {
                    "#1d4ed8"
                } else {
                    "#1e293b"
                };

                let weight = if is_header_row || cell.is_error {
                    "700"
                } else {
                    "400"
                };

                let (text_x, anchor, cls) = if cell.is_number && !grid.show_formulas {
                    (cx + w - 8.0, "end", "mono")
                } else {
                    (cx + 8.0, "start", if grid.show_formulas { "mono" } else { "font" })
                };

                svg.push_str(&format!(
                    r##"<text x="{text_x:.1}" y="{ty:.1}" class="{cls}" font-size="11.5" font-weight="{weight}" fill="{fill}" text-anchor="{anchor}">{txt}</text>
"##,
                    ty = y + 17.5,
                    txt = escape_svg(&text)
                ));
            }

            cx += w;
        }
    }

    // Legend footer
    let fy = origin_y + grid_h + 15.0;
    svg.push_str(&format!(
        r##"<text x="{origin_x:.1}" y="{fy:.1}" class="font" font-size="10" fill="#64748b">Blue corner = formula  ·  Green = edited input  ·  Yellow = recalculated  ·  Red = error  ·  ### = overflow</text>
</svg>
"##
    ));

    svg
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
