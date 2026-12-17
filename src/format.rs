use std::collections::HashMap;
use std::io::Cursor;

use quick_xml::Reader;
use quick_xml::events::Event;
use zip::ZipArchive;

#[derive(Debug, Clone, Default)]
pub struct FontStyle {
    pub bold: bool,
    pub italic: bool,
    pub color: Option<String>,
    pub name: Option<String>,
    pub size_pt: Option<f64>,
}

#[derive(Debug, Clone, Default)]
pub struct BorderStyle {
    pub top: Option<String>,
    pub bottom: Option<String>,
    pub left: Option<String>,
    pub right: Option<String>,
}

#[derive(Debug, Clone, Default)]
pub struct XfEntry {
    pub num_fmt_id: u32,
    pub font_id: usize,
    pub fill_id: usize,
    pub border_id: usize,
    pub align: Option<String>,
    pub wrap_text: bool,
}

#[derive(Debug, Clone, Default)]
pub struct CellVisualStyle {
    pub bg_color: Option<String>,
    pub fg_color: Option<String>,
    pub bold: bool,
    pub italic: bool,
    pub align: Option<String>,
    pub wrap_text: bool,
    pub font_name: Option<String>,
    pub font_size_pt: Option<f64>,
    pub border_top: Option<String>,
    pub border_bottom: Option<String>,
    pub border_left: Option<String>,
    pub border_right: Option<String>,
}

#[derive(Debug, Clone, Default)]
pub struct StyleRegistry {
    /// numFmtId -> format code string
    pub num_fmts: HashMap<u32, String>,
    /// cellXfs entries
    pub xfs: Vec<XfEntry>,
    pub fonts: Vec<FontStyle>,
    /// fill index -> solid hex color (#rrggbb) if any
    pub fills: Vec<Option<String>>,
    pub borders: Vec<BorderStyle>,
}

impl StyleRegistry {
    pub fn from_xlsx_bytes(bytes: &[u8]) -> Self {
        let mut reg = Self::with_builtin_formats();
        if crate::ooxml_sanitize::validate_xlsx_zip_safety(bytes).is_err() {
            return reg;
        }
        let Ok(mut archive) = ZipArchive::new(Cursor::new(bytes)) else {
            return reg;
        };
        let mut total_expanded = 0u64;
        let theme_palette = parse_workbook_theme_palette(&mut archive, &mut total_expanded);
        let Ok(raw_styles) = crate::ooxml_sanitize::read_zip_entry_bounded_bytes(
            &mut archive,
            "xl/styles.xml",
            &mut total_expanded,
        ) else {
            return reg;
        };
        let Ok(xml) = String::from_utf8(raw_styles) else {
            return reg;
        };

        let mut reader = Reader::from_str(&xml);
        let mut buf = Vec::new();
        let mut in_cell_xfs = false;
        let mut in_fonts = false;
        let mut in_fills = false;
        let mut in_borders = false;

        let mut cur_font: Option<FontStyle> = None;
        let mut cur_fill_solid = false;
        let mut cur_fill_color: Option<String> = None;
        let mut cur_border: Option<BorderStyle> = None;
        let mut cur_xf: Option<XfEntry> = None;

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(e)) => match e.local_name().as_ref() {
                    b"fonts" => in_fonts = true,
                    b"fills" => in_fills = true,
                    b"borders" => in_borders = true,
                    b"cellXfs" => in_cell_xfs = true,
                    b"numFmt" => parse_num_fmt_attrs(&e, &mut reg.num_fmts),
                    b"font" if in_fonts => cur_font = Some(FontStyle::default()),
                    b"b" if cur_font.is_some() => {
                        if let Some(ref mut f) = cur_font {
                            f.bold = !is_attr_zero(&e, b"val");
                        }
                    }
                    b"i" if cur_font.is_some() => {
                        if let Some(ref mut f) = cur_font {
                            f.italic = !is_attr_zero(&e, b"val");
                        }
                    }
                    b"color" if cur_font.is_some() => {
                        if let Some(ref mut f) = cur_font {
                            f.color = parse_xl_color(&e, &theme_palette);
                        }
                    }
                    b"sz" if cur_font.is_some() => {
                        if let Some(ref mut f) = cur_font {
                            f.size_pt = attr_f64(&e, b"val");
                        }
                    }
                    b"name" if cur_font.is_some() => {
                        if let Some(ref mut f) = cur_font {
                            f.name = attr_str(&e, b"val");
                        }
                    }
                    b"fill" if in_fills => {
                        cur_fill_solid = false;
                        cur_fill_color = None;
                    }
                    b"patternFill" if in_fills => {
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == b"patternType"
                                && let Ok(v) = attr.unescape_value()
                                && v.eq_ignore_ascii_case("solid")
                            {
                                cur_fill_solid = true;
                            }
                        }
                    }
                    b"fgColor" if in_fills && cur_fill_solid => {
                        cur_fill_color = parse_xl_color(&e, &theme_palette);
                    }
                    b"border" if in_borders => cur_border = Some(BorderStyle::default()),
                    b"top" | b"bottom" | b"left" | b"right" if cur_border.is_some() => {
                        apply_border_side(&e, cur_border.as_mut().unwrap());
                    }
                    b"xf" if in_cell_xfs => {
                        cur_xf = Some(parse_xf_attrs(&e));
                    }
                    b"alignment" if cur_xf.is_some() => {
                        apply_alignment_attrs(&e, cur_xf.as_mut().unwrap());
                    }
                    _ => {}
                },
                Ok(Event::Empty(e)) => match e.local_name().as_ref() {
                    b"numFmt" => parse_num_fmt_attrs(&e, &mut reg.num_fmts),
                    b"b" if cur_font.is_some() => {
                        if let Some(ref mut f) = cur_font {
                            f.bold = !is_attr_zero(&e, b"val");
                        }
                    }
                    b"i" if cur_font.is_some() => {
                        if let Some(ref mut f) = cur_font {
                            f.italic = !is_attr_zero(&e, b"val");
                        }
                    }
                    b"color" if cur_font.is_some() => {
                        if let Some(ref mut f) = cur_font {
                            f.color = parse_xl_color(&e, &theme_palette);
                        }
                    }
                    b"sz" if cur_font.is_some() => {
                        if let Some(ref mut f) = cur_font {
                            f.size_pt = attr_f64(&e, b"val");
                        }
                    }
                    b"name" if cur_font.is_some() => {
                        if let Some(ref mut f) = cur_font {
                            f.name = attr_str(&e, b"val");
                        }
                    }
                    b"fgColor" if in_fills && cur_fill_solid => {
                        cur_fill_color = parse_xl_color(&e, &theme_palette);
                    }
                    b"fill" if in_fills => reg.fills.push(None),
                    b"font" if in_fonts => reg.fonts.push(FontStyle::default()),
                    b"border" if in_borders => reg.borders.push(BorderStyle::default()),
                    b"top" | b"bottom" | b"left" | b"right" if cur_border.is_some() => {
                        apply_border_side(&e, cur_border.as_mut().unwrap());
                    }
                    b"xf" if in_cell_xfs => {
                        reg.xfs.push(parse_xf_attrs(&e));
                    }
                    b"alignment" if cur_xf.is_some() => {
                        apply_alignment_attrs(&e, cur_xf.as_mut().unwrap());
                    }
                    _ => {}
                },
                Ok(Event::End(e)) => match e.local_name().as_ref() {
                    b"fonts" => in_fonts = false,
                    b"fills" => in_fills = false,
                    b"borders" => in_borders = false,
                    b"cellXfs" => in_cell_xfs = false,
                    b"font" if in_fonts => {
                        if let Some(f) = cur_font.take() {
                            reg.fonts.push(f);
                        }
                    }
                    b"fill" if in_fills => {
                        reg.fills.push(if cur_fill_solid { cur_fill_color.take() } else { None });
                        cur_fill_solid = false;
                        cur_fill_color = None;
                    }
                    b"border" if in_borders => {
                        if let Some(b) = cur_border.take() {
                            reg.borders.push(b);
                        }
                    }
                    b"xf" if in_cell_xfs => {
                        if let Some(xf) = cur_xf.take() {
                            reg.xfs.push(xf);
                        }
                    }
                    _ => {}
                },
                Ok(Event::Eof) => break,
                Err(_) => break,
                _ => {}
            }
            buf.clear();
        }
        reg
    }

    fn with_builtin_formats() -> Self {
        let mut m = HashMap::new();
        m.insert(0, "General".into());
        m.insert(1, "0".into());
        m.insert(2, "0.00".into());
        m.insert(3, "#,##0".into());
        m.insert(4, "#,##0.00".into());
        m.insert(5, "$#,##0;($#,##0)".into());
        m.insert(6, "$#,##0;[Red]($#,##0)".into());
        m.insert(7, "$#,##0.00;($#,##0.00)".into());
        m.insert(8, "$#,##0.00;[Red]($#,##0.00)".into());
        m.insert(9, "0%".into());
        m.insert(10, "0.00%".into());
        m.insert(11, "0.00E+00".into());
        m.insert(14, "yyyy-mm-dd".into());
        m.insert(15, "d-mmm-yy".into());
        m.insert(16, "d-mmm".into());
        m.insert(17, "mmm-yy".into());
        m.insert(22, "m/d/yyyy".into());
        m.insert(37, "#,##0;(#,##0)".into());
        m.insert(38, "#,##0;[Red](#,##0)".into());
        m.insert(39, "#,##0.00;(#,##0.00)".into());
        m.insert(40, "#,##0.00;[Red](#,##0.00)".into());
        m.insert(44, "$#,##0.00;($#,##0.00)".into());
        Self {
            num_fmts: m,
            xfs: Vec::new(),
            fonts: Vec::new(),
            fills: Vec::new(),
            borders: Vec::new(),
        }
    }

    pub fn format_code_for_style(&self, style_idx: usize) -> Option<&str> {
        let fmt_id = self.xfs.get(style_idx)?.num_fmt_id;
        self.num_fmts.get(&fmt_id).map(|s| s.as_str())
    }

    pub fn visual_style(&self, style_idx: Option<usize>) -> CellVisualStyle {
        let Some(idx) = style_idx else {
            return CellVisualStyle::default();
        };
        let Some(xf) = self.xfs.get(idx) else {
            return CellVisualStyle::default();
        };
        let font = self.fonts.get(xf.font_id);
        let fill = self.fills.get(xf.fill_id).and_then(|c| c.clone());
        let border = self.borders.get(xf.border_id);
        CellVisualStyle {
            bg_color: fill,
            fg_color: font.and_then(|f| f.color.clone()),
            bold: font.map(|f| f.bold).unwrap_or(false),
            italic: font.map(|f| f.italic).unwrap_or(false),
            align: xf.align.clone(),
            wrap_text: xf.wrap_text,
            font_name: font.and_then(|f| f.name.clone()),
            font_size_pt: font.and_then(|f| f.size_pt),
            border_top: border.and_then(|b| b.top.clone()),
            border_bottom: border.and_then(|b| b.bottom.clone()),
            border_left: border.and_then(|b| b.left.clone()),
            border_right: border.and_then(|b| b.right.clone()),
        }
    }

    pub fn format_number_for_style(&self, val: f64, style_idx: Option<usize>) -> String {
        if !val.is_finite() {
            return "#NUM!".to_string();
        }
        let code = style_idx.and_then(|s| self.format_code_for_style(s));
        match code {
            Some(c) if !c.eq_ignore_ascii_case("General") => format_excel_number(val, c),
            _ => default_pretty_number(val),
        }
    }

    pub fn format_date_for_style(&self, serial: f64, style_idx: Option<usize>) -> String {
        if !serial.is_finite() || !(1.0..2_958_466.0).contains(&serial) {
            return default_pretty_number(serial);
        }
        let code = style_idx
            .and_then(|s| self.format_code_for_style(s))
            .filter(|c| is_excel_date_format(&strip_brackets(c)))
            .unwrap_or("yyyy-mm-dd");
        format_excel_date_serial(serial, &strip_brackets(code))
    }
}

fn is_attr_zero(e: &quick_xml::events::BytesStart<'_>, key: &[u8]) -> bool {
    for attr in e.attributes().flatten() {
        if attr.key.as_ref() == key
            && let Ok(v) = attr.unescape_value()
            && (v == "0" || v.eq_ignore_ascii_case("false"))
        {
            return true;
        }
    }
    false
}

fn parse_xf_attrs(e: &quick_xml::events::BytesStart<'_>) -> XfEntry {
    let mut xf = XfEntry::default();
    for attr in e.attributes().flatten() {
        match attr.key.as_ref() {
            b"numFmtId" => {
                if let Ok(v) = attr.unescape_value()
                    && let Ok(n) = v.parse::<u32>()
                {
                    xf.num_fmt_id = n;
                }
            }
            b"fontId" => {
                if let Ok(v) = attr.unescape_value()
                    && let Ok(n) = v.parse::<usize>()
                {
                    xf.font_id = n;
                }
            }
            b"fillId" => {
                if let Ok(v) = attr.unescape_value()
                    && let Ok(n) = v.parse::<usize>()
                {
                    xf.fill_id = n;
                }
            }
            b"borderId" => {
                if let Ok(v) = attr.unescape_value()
                    && let Ok(n) = v.parse::<usize>()
                {
                    xf.border_id = n;
                }
            }
            _ => {}
        }
    }
    xf
}

fn apply_border_side(e: &quick_xml::events::BytesStart<'_>, border: &mut BorderStyle) {
    let mut style = None;
    for attr in e.attributes().flatten() {
        if attr.key.as_ref() == b"style"
            && let Ok(v) = attr.unescape_value()
        {
            style = Some(v.into_owned());
        }
    }
    if style.is_none() {
        return;
    }
    match e.local_name().as_ref() {
        b"top" => border.top = style,
        b"bottom" => border.bottom = style,
        b"left" => border.left = style,
        b"right" => border.right = style,
        _ => {}
    }
}

fn attr_str(e: &quick_xml::events::BytesStart<'_>, key: &[u8]) -> Option<String> {
    for attr in e.attributes().flatten() {
        if attr.key.as_ref() == key
            && let Ok(v) = attr.unescape_value()
        {
            return Some(v.into_owned());
        }
    }
    None
}

fn attr_f64(e: &quick_xml::events::BytesStart<'_>, key: &[u8]) -> Option<f64> {
    attr_str(e, key)?.parse::<f64>().ok()
}

fn apply_alignment_attrs(e: &quick_xml::events::BytesStart<'_>, xf: &mut XfEntry) {
    for attr in e.attributes().flatten() {
        match attr.key.as_ref() {
            b"horizontal" => {
                if let Ok(v) = attr.unescape_value() {
                    xf.align = Some(v.into_owned());
                }
            }
            b"wrapText" => {
                if let Ok(v) = attr.unescape_value()
                    && (v == "1" || v.eq_ignore_ascii_case("true"))
                {
                    xf.wrap_text = true;
                }
            }
            _ => {}
        }
    }
}

/// Default Office 2013+ theme palette (lt1, dk1, lt2, dk2, accent1..6, hlink, folHlink).
const DEFAULT_THEME_PALETTE: [[u8; 3]; 12] = [
    [255, 255, 255], // 0: lt1
    [0, 0, 0],       // 1: dk1
    [231, 230, 230], // 2: lt2
    [68, 84, 106],   // 3: dk2
    [68, 114, 196],  // 4: accent1
    [237, 125, 49],  // 5: accent2
    [165, 165, 165], // 6: accent3
    [255, 192, 0],   // 7: accent4
    [91, 155, 213],  // 8: accent5
    [112, 173, 71],  // 9: accent6
    [5, 99, 193],    // 10: hlink
    [149, 79, 114],  // 11: folHlink
];

fn parse_hex_rgb(hex: &str) -> Option<[u8; 3]> {
    let h = hex.trim().trim_start_matches('#');
    let s = if h.len() == 8 { &h[2..8] } else if h.len() == 6 { h } else { return None };
    let r = u8::from_str_radix(&s[0..2], 16).ok()?;
    let g = u8::from_str_radix(&s[2..4], 16).ok()?;
    let b = u8::from_str_radix(&s[4..6], 16).ok()?;
    Some([r, g, b])
}

/// Parse real OOXML theme colors from `xl/theme/theme1.xml` (`<a:clrScheme>`).
fn parse_workbook_theme_palette(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    total_expanded: &mut u64,
) -> [[u8; 3]; 12] {
    let mut palette = DEFAULT_THEME_PALETTE;
    let Ok(raw_theme) = crate::ooxml_sanitize::read_zip_entry_bounded_bytes(
        archive,
        "xl/theme/theme1.xml",
        total_expanded,
    ) else {
        return palette;
    };
    let Ok(xml) = String::from_utf8(raw_theme) else {
        return palette;
    };

    let mut reader = Reader::from_str(&xml);
    let mut buf = Vec::new();
    let mut in_clr_scheme = false;
    let mut cur_slot: Option<usize> = None;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => match e.local_name().as_ref() {
                b"clrScheme" => in_clr_scheme = true,
                slot if in_clr_scheme => {
                    cur_slot = match slot {
                        b"lt1" => Some(0),
                        b"dk1" => Some(1),
                        b"lt2" => Some(2),
                        b"dk2" => Some(3),
                        b"accent1" => Some(4),
                        b"accent2" => Some(5),
                        b"accent3" => Some(6),
                        b"accent4" => Some(7),
                        b"accent5" => Some(8),
                        b"accent6" => Some(9),
                        b"hlink" => Some(10),
                        b"folHlink" => Some(11),
                        _ => cur_slot,
                    };
                }
                _ => {}
            },
            Ok(Event::Empty(e)) if in_clr_scheme && cur_slot.is_some() => {
                let slot = cur_slot.unwrap();
                match e.local_name().as_ref() {
                    b"srgbClr" => {
                        if let Some(val) = attr_str(&e, b"val")
                            && let Some(rgb) = parse_hex_rgb(&val)
                        {
                            palette[slot] = rgb;
                        }
                    }
                    b"sysClr" => {
                        if let Some(val) = attr_str(&e, b"lastClr")
                            && let Some(rgb) = parse_hex_rgb(&val)
                        {
                            palette[slot] = rgb;
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::End(e)) => match e.local_name().as_ref() {
                b"clrScheme" => break,
                b"lt1" | b"dk1" | b"lt2" | b"dk2" | b"accent1" | b"accent2" | b"accent3"
                | b"accent4" | b"accent5" | b"accent6" | b"hlink" | b"folHlink" => {
                    cur_slot = None;
                }
                _ => {}
            },
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
        buf.clear();
    }

    palette
}

fn parse_xl_color(
    e: &quick_xml::events::BytesStart<'_>,
    theme_palette: &[[u8; 3]; 12],
) -> Option<String> {
    let mut rgb = None;
    let mut theme = None;
    let mut tint = 0.0_f64;
    for attr in e.attributes().flatten() {
        match attr.key.as_ref() {
            b"rgb" => {
                if let Ok(v) = attr.unescape_value() {
                    rgb = Some(v.into_owned());
                }
            }
            b"theme" => {
                if let Ok(v) = attr.unescape_value()
                    && let Ok(n) = v.parse::<usize>()
                {
                    theme = Some(n);
                }
            }
            b"tint" => {
                if let Ok(v) = attr.unescape_value()
                    && let Ok(t) = v.parse::<f64>()
                {
                    tint = t;
                }
            }
            _ => {}
        }
    }
    if let Some(raw) = rgb {
        let hex = raw.trim_start_matches('#');
        let rrggbb = if hex.len() == 8 {
            &hex[2..8]
        } else if hex.len() == 6 {
            hex
        } else {
            return None;
        };
        if rrggbb.chars().all(|c| c.is_ascii_hexdigit()) {
            return Some(format!("#{}", rrggbb.to_ascii_lowercase()));
        }
    }
    if let Some(t_idx) = theme {
        let base = *theme_palette.get(t_idx)?;
        let apply_tint = |ch: u8| -> u8 {
            let v = ch as f64;
            let out = if tint < 0.0 {
                v * (1.0 + tint)
            } else {
                v + (255.0 - v) * tint
            };
            out.clamp(0.0, 255.0).round() as u8
        };
        return Some(format!(
            "#{:02x}{:02x}{:02x}",
            apply_tint(base[0]),
            apply_tint(base[1]),
            apply_tint(base[2])
        ));
    }
    None
}

fn parse_num_fmt_attrs(e: &quick_xml::events::BytesStart<'_>, map: &mut HashMap<u32, String>) {
    let mut id = None;
    let mut code = None;
    for attr in e.attributes().flatten() {
        match attr.key.as_ref() {
            b"numFmtId" => id = attr.unescape_value().ok().and_then(|s| s.parse::<u32>().ok()),
            b"formatCode" => code = attr.unescape_value().ok().map(|s| s.into_owned()),
            _ => {}
        }
    }
    if let (Some(i), Some(c)) = (id, code) {
        map.insert(i, c);
    }
}

pub fn default_pretty_number(n: f64) -> String {
    if n.fract().abs() < 1e-10 && n.abs() < 1e15 {
        let rounded = n.round() as i64;
        if rounded.abs() >= 1000 {
            add_thousands_sep(&rounded.to_string())
        } else {
            rounded.to_string()
        }
    } else if n.abs() >= 1000.0 {
        let s = format!("{n:.2}");
        add_thousands_sep_decimal(&s)
    } else {
        let s = format!("{n:.4}");
        s.trim_end_matches('0').trim_end_matches('.').to_string()
    }
}

pub fn format_excel_number(val: f64, fmt_code: &str) -> String {
    // Pick positive/negative section if ';' separated
    let sections: Vec<&str> = fmt_code.split(';').collect();
    let negative = val < 0.0;
    let abs_val = val.abs();
    let active = if negative && sections.len() >= 2 {
        sections[1]
    } else {
        sections[0]
    };

    // Strip color/locale tags like [Red], [$USD-409]
    let cleaned = strip_brackets(active);
    if is_excel_date_format(&cleaned) && val >= 1.0 && val < 2_958_466.0 {
        return format_excel_date_serial(val, &cleaned);
    }

    let use_parens = negative && cleaned.contains('(') && cleaned.contains(')');
    let is_percent = cleaned.contains('%');
    let currency_prefix = if cleaned.contains('$') {
        "$"
    } else if cleaned.contains('€') {
        "€"
    } else if cleaned.contains('£') {
        "£"
    } else if cleaned.contains('₹') {
        "₹"
    } else {
        ""
    };
    let use_commas = cleaned.contains(',');

    // Count decimal places after '.'
    let decimals = if let Some((_, after_dot)) = cleaned.split_once('.') {
        after_dot
            .chars()
            .take_while(|c| matches!(c, '0' | '#' | '?'))
            .count()
            .min(6)
    } else {
        0
    };

    let scaled = if is_percent { abs_val * 100.0 } else { abs_val };
    let raw_num = format!("{scaled:.prec$}", prec = decimals);
    let formatted_num = if use_commas {
        add_thousands_sep_decimal(&raw_num)
    } else {
        raw_num
    };

    let suffix = if is_percent { "%" } else { "" };
    if use_parens {
        format!("({currency_prefix}{formatted_num}{suffix})")
    } else if negative {
        format!("-{currency_prefix}{formatted_num}{suffix}")
    } else {
        format!("{currency_prefix}{formatted_num}{suffix}")
    }
}

fn is_excel_date_format(cleaned: &str) -> bool {
    let lower = cleaned.to_ascii_lowercase();
    if lower.contains('#') || lower.contains('0') || lower.contains('%') {
        return false;
    }
    lower.contains("yy") || lower.contains("dd") || lower.contains("mmm") || lower.contains("m/d") || lower.contains("d/m")
}

/// Convert Excel 1900-system date serial (handling Lotus 1-2-3 1900-02-29 leap bug) to (year, month, day).
fn excel_serial_to_ymd(serial: i64) -> (i32, u32, u32) {
    // Serial 1 = 1900-01-01; serial 60 = fictitious 1900-02-29; serial 61 = 1900-03-01.
    // Days since Unix epoch (1970-01-01 = serial 25569):
    let adjusted = if serial >= 60 { serial - 25569 } else { serial - 25568 };
    // Howard Hinnant civil_from_days algorithm (exact proleptic Gregorian)
    let z = adjusted + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = (z - era * 146_097) as u64;
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146_096) / 365;
    let y = yoe as i64 + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    let year = if m <= 2 { y + 1 } else { y };
    (year as i32, m as u32, d as u32)
}

pub fn format_excel_date_serial(val: f64, cleaned: &str) -> String {
    let (y, m, d) = excel_serial_to_ymd(val.floor() as i64);
    let lower = cleaned.to_ascii_lowercase();
    const MONTHS: [&str; 12] = [
        "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
    ];
    let mon = MONTHS.get(m.saturating_sub(1) as usize).copied().unwrap_or("Jan");
    if lower.contains("mmm") {
        if lower.contains("yyyy") {
            format!("{d:02}-{mon}-{y:04}")
        } else {
            format!("{d:02}-{mon}-{:02}", y.rem_euclid(100))
        }
    } else if lower.starts_with("yyyy") {
        format!("{y:04}-{m:02}-{d:02}")
    } else {
        format!("{m}/{d}/{y:04}")
    }
}

fn strip_brackets(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let mut depth = 0usize;
    let mut in_quote = false;
    for ch in s.chars() {
        if ch == '"' {
            in_quote = !in_quote;
            continue;
        }
        if in_quote {
            out.push(ch);
            continue;
        }
        if ch == '[' {
            depth += 1;
            continue;
        }
        if ch == ']' {
            depth = depth.saturating_sub(1);
            continue;
        }
        if depth == 0 && ch != '_' && ch != '*' && ch != '\\' {
            out.push(ch);
        }
    }
    out
}

fn add_thousands_sep_decimal(s: &str) -> String {
    if let Some((int_part, frac)) = s.split_once('.') {
        format!("{}.{}", add_thousands_sep(int_part), frac)
    } else {
        add_thousands_sep(s)
    }
}

fn add_thousands_sep(int_str: &str) -> String {
    let (neg, digits) = match int_str.strip_prefix('-') {
        Some(rest) => (true, rest),
        None => (false, int_str),
    };
    let mut out = String::with_capacity(digits.len() + digits.len() / 3 + 1);
    if neg {
        out.push('-');
    }
    let len = digits.len();
    for (i, ch) in digits.chars().enumerate() {
        if i > 0 && (len - i).is_multiple_of(3) {
            out.push(',');
        }
        out.push(ch);
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_excel_formatting() {
        assert_eq!(format_excel_number(1800000.0, "$#,##0;($#,##0)"), "$1,800,000");
        assert_eq!(format_excel_number(-11000.0, "$#,##0;($#,##0)"), "($11,000)");
        assert_eq!(format_excel_number(0.225, "0.0%"), "22.5%");
        assert_eq!(default_pretty_number(2784150.0), "2,784,150");
    }
}
