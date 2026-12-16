use std::collections::BTreeMap;
use std::io::{Cursor, Read, Write};

use anyhow::Result;
use serde::Deserialize;
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

use crate::address::{parse_a1_coords, parse_range_ref};
use crate::xml_patch::inspect_zip_package;

/// Named Excel theme color palette for `sheetforge create`.
#[derive(Debug, Clone, Copy)]
pub struct ExcelThemePalette {
    pub name: &'static str,
    pub primary_dark: &'static str,
    pub primary_accent: &'static str,
    pub subtitle_fill: &'static str,
    pub subtitle_fg: &'static str,
    pub total_fill: &'static str,
    pub highlight_fill: &'static str,
    pub highlight_fg: &'static str,
    pub input_fill: &'static str,
    pub input_fg: &'static str,
    pub border_color: &'static str,
}

pub fn resolve_theme_palette(name: Option<&str>) -> ExcelThemePalette {
    match name.unwrap_or("navy").trim().to_ascii_lowercase().as_str() {
        "slate" | "wallstreet" | "charcoal" => ExcelThemePalette {
            name: "WallStreetSlate",
            primary_dark: "1E293B",
            primary_accent: "334155",
            subtitle_fill: "E2E8F0",
            subtitle_fg: "1E293B",
            total_fill: "F1F5F9",
            highlight_fill: "ECFDF5",
            highlight_fg: "14532D",
            input_fill: "EFF6FF",
            input_fg: "1D4ED8",
            border_color: "334155",
        },
        "emerald" | "forest" | "green" => ExcelThemePalette {
            name: "ExecutiveEmerald",
            primary_dark: "064E3B",
            primary_accent: "047857",
            subtitle_fill: "D1FAE5",
            subtitle_fg: "065F46",
            total_fill: "F0FDF4",
            highlight_fill: "FEF3C7",
            highlight_fg: "92400E",
            input_fill: "EFF6FF",
            input_fg: "1D4ED8",
            border_color: "065F46",
        },
        "crimson" | "burgundy" | "red" => ExcelThemePalette {
            name: "ExecutiveCrimson",
            primary_dark: "7F1D1D",
            primary_accent: "991B1B",
            subtitle_fill: "FEE2E2",
            subtitle_fg: "7F1D1D",
            total_fill: "FEF2F2",
            highlight_fill: "ECFDF5",
            highlight_fg: "065F46",
            input_fill: "EFF6FF",
            input_fg: "1D4ED8",
            border_color: "7F1D1D",
        },
        "monochrome" | "mono" | "sec" | "print" => ExcelThemePalette {
            name: "MonochromeSEC",
            primary_dark: "111827",
            primary_accent: "374151",
            subtitle_fill: "F3F4F6",
            subtitle_fg: "111827",
            total_fill: "F9FAFB",
            highlight_fill: "E5E7EB",
            highlight_fg: "111827",
            input_fill: "F3F4F6",
            input_fg: "1D4ED8",
            border_color: "111827",
        },
        "modern" | "aptos" | "teal" | "office2023" => ExcelThemePalette {
            name: "ModernAptos",
            primary_dark: "0F4C5C",
            primary_accent: "156082",
            subtitle_fill: "E0F2FE",
            subtitle_fg: "0C4A6E",
            total_fill: "F0F9FF",
            highlight_fill: "ECFDF5",
            highlight_fg: "065F46",
            input_fill: "EFF6FF",
            input_fg: "0369A1",
            border_color: "156082",
        },
        _ => ExcelThemePalette {
            name: "ClassicNavy",
            primary_dark: "0F172A",
            primary_accent: "1E3A8A",
            subtitle_fill: "DBEAFE",
            subtitle_fg: "1E3A8A",
            total_fill: "F1F5F9",
            highlight_fill: "ECFDF5",
            highlight_fg: "065F46",
            input_fill: "EFF6FF",
            input_fg: "1D4ED8",
            border_color: "334155",
        },
    }
}

/// Built-in board-ready style options for newly created workbooks.
#[derive(Debug, Clone, Default, Deserialize)]
pub struct SheetStyleSpec {
    /// Named Excel theme: "navy" (default), "slate"/"wallstreet", "emerald", "crimson", "monochrome", "modern"/"aptos"
    #[serde(default)]
    pub theme: Option<String>,
    /// Preferred font family (e.g. "Calibri", "Aptos", "Arial", "Helvetica Neue", "IBM Plex Sans")
    #[serde(default)]
    pub font_name: Option<String>,
    /// Preferred base body font size in Excel points (default 11.0; banner/subtitle scale proportionally)
    #[serde(default)]
    pub font_size: Option<f64>,
    /// Style row 1 as a bold header row
    #[serde(default)]
    pub header_row: bool,
    /// Freeze row 1 in Excel (or use `freeze_row` for custom split row)
    #[serde(default)]
    pub freeze_header: bool,
    /// Freeze top N rows in Excel (e.g. 4 freezes rows 1..=4, topLeftCell="A5")
    #[serde(default)]
    pub freeze_row: Option<u32>,
    /// Auto-size column widths from cell content (prevents ### in Excel)
    #[serde(default)]
    pub auto_width: bool,
    /// Merged cell ranges, e.g. ["A1:F1", "A2:F2"]
    #[serde(default)]
    pub merges: Vec<String>,
    /// Map of A1 range or single cell -> style name
    #[serde(default)]
    pub formats: BTreeMap<String, String>,
    /// Optional explicit column widths (e.g. {"A": 24.0, "B": 15.0})
    #[serde(default)]
    pub col_widths: BTreeMap<String, f64>,
    /// Optional explicit row heights in points (e.g. {1: 28.0, 4: 22.0})
    #[serde(default)]
    pub row_heights: BTreeMap<u32, f64>,
}

fn build_styles_xml(palette: &ExcelThemePalette, font_name: &str, body_pt: f64) -> String {
    let f = escape_xml_attr(font_name);
    let body = body_pt.clamp(8.0, 20.0);
    let banner = (body + 2.0).min(24.0);
    let sub = (body - 1.0).max(8.0);
    format!(
        r##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="4">
    <numFmt numFmtId="164" formatCode="$#,##0;($#,##0);&quot;-&quot;"/>
    <numFmt numFmtId="165" formatCode="0.0%"/>
    <numFmt numFmtId="166" formatCode="#,##0;(#,##0);&quot;-&quot;"/>
    <numFmt numFmtId="167" formatCode="#,##0.00;(#,##0.00);&quot;-&quot;"/>
  </numFmts>
  <fonts count="7">
    <font><sz val="{body:.1}"/><color rgb="FF1E293B"/><name val="{f}"/></font>
    <font><b/><sz val="{body:.1}"/><color rgb="FFFFFFFF"/><name val="{f}"/></font>
    <font><b/><sz val="{body:.1}"/><color rgb="FF{pdark}"/><name val="{f}"/></font>
    <font><b/><sz val="{banner:.1}"/><color rgb="FFFFFFFF"/><name val="{f}"/></font>
    <font><i/><sz val="{sub:.1}"/><color rgb="FF{subfg}"/><name val="{f}"/></font>
    <font><b/><sz val="{body:.1}"/><color rgb="FF{hfg}"/><name val="{f}"/></font>
    <font><sz val="{body:.1}"/><color rgb="FF{ifg}"/><name val="{f}"/></font>
  </fonts>
  <fills count="8">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF{pdark}"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF{tfill}"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF{subfill}"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF{pacc}"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF{hfill}"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF{ifill}"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="3">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border><left/><right/><top style="thin"><color rgb="FF{bcol}"/></top><bottom style="double"><color rgb="FF{pdark}"/></bottom><diagonal/></border>
    <border><left/><right/><top style="thin"><color rgb="FF{bcol}"/></top><bottom style="thin"><color rgb="FF{bcol}"/></bottom><diagonal/></border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="21">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="167" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="164" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="3" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="4" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="1" fillId="5" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="164" fontId="2" fillId="3" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="5" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="164" fontId="5" fillId="6" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="165" fontId="5" fillId="6" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="6" fillId="7" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="164" fontId="6" fillId="7" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1"/>
    <xf numFmtId="165" fontId="6" fillId="7" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1"/>
    <xf numFmtId="165" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="1" fillId="5" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>"##,
        pdark = palette.primary_dark,
        pacc = palette.primary_accent,
        subfill = palette.subtitle_fill,
        subfg = palette.subtitle_fg,
        tfill = palette.total_fill,
        hfill = palette.highlight_fill,
        hfg = palette.highlight_fg,
        ifill = palette.input_fill,
        ifg = palette.input_fg,
        bcol = palette.border_color,
    )
}

fn build_theme_xml(palette: &ExcelThemePalette, font_name: &str) -> String {
    let f = escape_xml_attr(font_name);
    format!(
        r##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="{tname}">
  <a:themeElements>
    <a:clrScheme name="{tname}">
      <a:dk1><a:srgbClr val="0F172A"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="{pdark}"/></a:dk2>
      <a:lt2><a:srgbClr val="{tfill}"/></a:lt2>
      <a:accent1><a:srgbClr val="{pacc}"/></a:accent1>
      <a:accent2><a:srgbClr val="{hfg}"/></a:accent2>
      <a:accent3><a:srgbClr val="{ifg}"/></a:accent3>
      <a:accent4><a:srgbClr val="D97706"/></a:accent4>
      <a:accent5><a:srgbClr val="7C3AED"/></a:accent5>
      <a:accent6><a:srgbClr val="0891B2"/></a:accent6>
      <a:hlink><a:srgbClr val="{ifg}"/></a:hlink>
      <a:folHlink><a:srgbClr val="6D28D9"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="{tname}">
      <a:majorFont><a:latin typeface="{f}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="{f}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>"##,
        tname = palette.name,
        pdark = palette.primary_dark,
        pacc = palette.primary_accent,
        tfill = palette.total_fill,
        hfg = palette.highlight_fg,
        ifg = palette.input_fg,
    )
}

fn escape_xml_attr(s: &str) -> String {
    s.replace('&', "&amp;")
        .replace('"', "&quot;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

fn style_name_to_id(name: &str) -> Option<usize> {
    match name.trim().to_ascii_lowercase().as_str() {
        "general" | "default" => Some(0),
        "header" => Some(1),
        "currency" | "usd" | "money" => Some(2),
        "percent" | "pct" => Some(3),
        "integer" | "int" => Some(4),
        "decimal" | "number" | "float" => Some(5),
        "total" | "total_label" | "bold" => Some(6),
        "total_currency" | "total_money" => Some(7),
        "banner" | "title" => Some(8),
        "subtitle" => Some(9),
        "section" | "table_header" => Some(10),
        "subtotal" | "subtotal_label" => Some(11),
        "subtotal_currency" | "subtotal_money" => Some(12),
        "highlight" | "highlight_label" | "ebitda" => Some(13),
        "highlight_currency" | "ebitda_currency" => Some(14),
        "highlight_percent" | "ebitda_percent" => Some(15),
        "input" | "assumption" => Some(16),
        "input_currency" => Some(17),
        "input_percent" => Some(18),
        "total_percent" => Some(19),
        "section_left" | "table_header_left" => Some(20),
        _ => None,
    }
}

/// Apply board-ready styles, Excel theme XML, font/size preferences, merged headers, column widths, row heights, and frozen panes.
pub fn apply_create_styles(
    xlsx_bytes: &[u8],
    sheet_styles: &BTreeMap<String, SheetStyleSpec>,
    col_content_widths: &BTreeMap<String, BTreeMap<u32, usize>>,
    workbook_theme: Option<&str>,
    workbook_font: Option<&str>,
    workbook_font_size: Option<f64>,
) -> Result<Vec<u8>> {
    if sheet_styles.is_empty()
        && workbook_theme.is_none()
        && workbook_font.is_none()
        && workbook_font_size.is_none()
    {
        return Ok(xlsx_bytes.to_vec());
    }

    let first_theme = sheet_styles
        .values()
        .find_map(|s| s.theme.as_deref())
        .or(workbook_theme);
    let first_font = sheet_styles
        .values()
        .find_map(|s| s.font_name.as_deref())
        .or(workbook_font)
        .unwrap_or("Calibri");
    let first_size = sheet_styles
        .values()
        .find_map(|s| s.font_size)
        .or(workbook_font_size)
        .unwrap_or(11.0);

    let palette = resolve_theme_palette(first_theme);
    let styles_xml = build_styles_xml(&palette, first_font, first_size);
    let theme_xml = build_theme_xml(&palette, first_font);

    let inv = inspect_zip_package(xlsx_bytes)?;
    let path_to_sheet: BTreeMap<String, String> = inv
        .sheet_xml_paths
        .iter()
        .map(|(k, v)| (v.clone(), k.clone()))
        .collect();

    let mut archive = ZipArchive::new(Cursor::new(xlsx_bytes))?;
    let mut has_styles_part = false;
    let mut has_theme_part = false;
    for i in 0..archive.len() {
        let nm = archive.by_index(i)?.name().to_string();
        if nm == "xl/styles.xml" {
            has_styles_part = true;
        } else if nm == "xl/theme/theme1.xml" {
            has_theme_part = true;
        }
    }

    let mut out_buf = Vec::with_capacity(xlsx_bytes.len() + 12_288);
    {
        let mut writer = ZipWriter::new(Cursor::new(&mut out_buf));
        let opts = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);

        for i in 0..archive.len() {
            let mut file = archive.by_index(i)?;
            let name = file.name().to_string();

            if name == "xl/styles.xml" {
                writer.start_file(&name, opts)?;
                writer.write_all(styles_xml.as_bytes())?;
                continue;
            }
            if name == "xl/theme/theme1.xml" {
                writer.start_file(&name, opts)?;
                writer.write_all(theme_xml.as_bytes())?;
                continue;
            }

            if name == "[Content_Types].xml" && (!has_styles_part || !has_theme_part) {
                let mut xml = String::new();
                file.read_to_string(&mut xml)?;
                if !has_styles_part && !xml.contains("/xl/styles.xml") {
                    xml = xml.replace(
                        "</Types>",
                        r#"<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>"#,
                    );
                }
                if !has_theme_part && !xml.contains("/xl/theme/theme1.xml") {
                    xml = xml.replace(
                        "</Types>",
                        r#"<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>"#,
                    );
                }
                writer.start_file(&name, opts)?;
                writer.write_all(xml.as_bytes())?;
                continue;
            }

            if name == "xl/_rels/workbook.xml.rels" && (!has_styles_part || !has_theme_part) {
                let mut xml = String::new();
                file.read_to_string(&mut xml)?;
                if !has_styles_part && !xml.contains("styles.xml") {
                    xml = xml.replace(
                        "</Relationships>",
                        r#"<Relationship Id="rIdStyles99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#,
                    );
                }
                if !has_theme_part && !xml.contains("theme/theme1.xml") {
                    xml = xml.replace(
                        "</Relationships>",
                        r#"<Relationship Id="rIdTheme98" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>"#,
                    );
                }
                writer.start_file(&name, opts)?;
                writer.write_all(xml.as_bytes())?;
                continue;
            }

            if let Some(sheet_name) = path_to_sheet.get(&name)
                && let Some(style_spec) = sheet_styles.get(sheet_name)
            {
                let mut xml = String::new();
                file.read_to_string(&mut xml)?;
                let widths = col_content_widths.get(sheet_name);
                let patched = style_worksheet_xml(&xml, style_spec, widths);
                writer.start_file(&name, opts)?;
                writer.write_all(patched.as_bytes())?;
                continue;
            }

            writer.raw_copy_file(file)?;
        }

        if !has_styles_part {
            writer.start_file("xl/styles.xml", opts)?;
            writer.write_all(styles_xml.as_bytes())?;
        }
        if !has_theme_part {
            writer.start_file("xl/theme/theme1.xml", opts)?;
            writer.write_all(theme_xml.as_bytes())?;
        }
        writer.finish()?;
    }

    Ok(out_buf)
}

fn style_worksheet_xml(
    xml: &str,
    spec: &SheetStyleSpec,
    content_widths: Option<&BTreeMap<u32, usize>>,
) -> String {
    let mut cell_style_map: BTreeMap<(u32, u32), usize> = BTreeMap::new();
    for (range_str, fmt_name) in &spec.formats {
        let Some(sid) = style_name_to_id(fmt_name) else {
            continue;
        };
        if let Ok(r) = parse_range_ref(range_str) {
            let er = if r.end_row == 0 { r.start_row } else { r.end_row };
            let ec = if r.end_col == 0 { r.start_col } else { r.end_col };
            for row in r.start_row..=er.min(r.start_row + 50_000) {
                for col in r.start_col..=ec.min(r.start_col + 256) {
                    cell_style_map.insert((row, col), sid);
                }
            }
        }
    }

    // 1. Inject style index s="..." into matching <c r="..."> tags
    let mut working = String::with_capacity(xml.len() + 1024);
    let mut pos = 0usize;
    while let Some(rel) = xml[pos..].find("<c ") {
        let start = pos + rel;
        working.push_str(&xml[pos..start]);
        let Some(gt_rel) = xml[start..].find('>') else {
            working.push_str(&xml[start..]);
            pos = xml.len();
            break;
        };
        let end = start + gt_rel;
        let tag = &xml[start..=end];

        let mut desired_style = None;
        if let Some(a1) = extract_attr(tag, "r")
            && let Ok((r, c)) = parse_a1_coords(&a1)
        {
            if let Some(&sid) = cell_style_map.get(&(r, c)) {
                desired_style = Some(sid);
            } else if spec.header_row && r == 1 {
                desired_style = Some(1);
            }
        }

        if let Some(sid) = desired_style {
            working.push_str(&set_style_attr(tag, sid));
        } else {
            working.push_str(tag);
        }
        pos = end + 1;
    }
    working.push_str(&xml[pos..]);

    // 1b. Inject explicit <row ht="..." customHeight="1"> when requested
    if !spec.row_heights.is_empty() {
        let mut out = String::with_capacity(working.len() + 256);
        let mut rpos = 0usize;
        while let Some(rel) = working[rpos..].find("<row ") {
            let start = rpos + rel;
            out.push_str(&working[rpos..start]);
            let Some(gt_rel) = working[start..].find('>') else {
                out.push_str(&working[start..]);
                rpos = working.len();
                break;
            };
            let end = start + gt_rel;
            let tag = &working[start..=end];
            if let Some(r_str) = extract_attr(tag, "r")
                && let Ok(r_num) = r_str.parse::<u32>()
                && let Some(&ht) = spec.row_heights.get(&r_num)
                && !tag.contains(" ht=")
            {
                if let Some(prefix) = tag.strip_suffix("/>") {
                    out.push_str(&format!(r#"{prefix} ht="{ht:.1}" customHeight="1"/>"#));
                } else if let Some(prefix) = tag.strip_suffix('>') {
                    out.push_str(&format!(r#"{prefix} ht="{ht:.1}" customHeight="1">"#));
                } else {
                    out.push_str(tag);
                }
            } else {
                out.push_str(tag);
            }
            rpos = end + 1;
        }
        out.push_str(&working[rpos..]);
        working = out;
    }

    // 2. Inject <sheetViews> frozen pane if requested
    let freeze_split = spec
        .freeze_row
        .filter(|&r| r > 0)
        .or_else(|| if spec.freeze_header { Some(1) } else { None });
    if let Some(y_split) = freeze_split
        && !working.contains("<pane ")
    {
        let top_left_row = y_split + 1;
        let freeze_block = format!(
            r#"<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="{y_split}" topLeftCell="A{top_left_row}" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>"#
        );
        if let Some(sv_start) = working.find("<sheetViews>")
            && let Some(sv_end_rel) = working[sv_start..].find("</sheetViews>")
        {
            let sv_end = sv_start + sv_end_rel + "</sheetViews>".len();
            working = format!("{}{}{}", &working[..sv_start], freeze_block, &working[sv_end..]);
        } else if let Some(sd) = working.find("<sheetData") {
            working = format!("{}{}{}", &working[..sd], freeze_block, &working[sd..]);
        }
    }

    // 3. Inject <cols> column widths (auto_width + explicit overrides)
    let mut final_widths: BTreeMap<u32, f64> = BTreeMap::new();
    if spec.auto_width
        && let Some(cw) = content_widths
    {
        for (&col, &max_chars) in cw {
            let w = (max_chars as f64 + 4.0).clamp(11.0, 42.0);
            final_widths.insert(col, w);
        }
    }
    for (col_key, &w) in &spec.col_widths {
        if let Ok(col) = crate::address::letters_to_col(col_key) {
            final_widths.insert(col, w);
        } else if let Ok(col) = col_key.parse::<u32>() {
            final_widths.insert(col, w);
        }
    }

    if !final_widths.is_empty() && !working.contains("<cols>") {
        let mut cols_xml = String::from("<cols>");
        for (col, w) in final_widths {
            cols_xml.push_str(&format!(
                r#"<col min="{col}" max="{col}" width="{w:.1}" customWidth="1"/>"#
            ));
        }
        cols_xml.push_str("</cols>");
        if let Some(sd) = working.find("<sheetData") {
            working = format!("{}{}{}", &working[..sd], cols_xml, &working[sd..]);
        }
    }

    // 4. Inject <mergeCells> for merged headers/banners right after </sheetData>
    if !spec.merges.is_empty() && !working.contains("<mergeCells") {
        let mut valid_merges = Vec::new();
        for m in &spec.merges {
            let trimmed = m.trim().to_ascii_uppercase();
            if trimmed.contains(':') && parse_range_ref(&trimmed).is_ok() {
                valid_merges.push(trimmed);
            }
        }
        if !valid_merges.is_empty() {
            let mut mc_xml = format!(r#"<mergeCells count="{}">"#, valid_merges.len());
            for ref_str in &valid_merges {
                mc_xml.push_str(&format!(r#"<mergeCell ref="{ref_str}"/>"#));
            }
            mc_xml.push_str("</mergeCells>");
            if let Some(sd_end) = working.find("</sheetData>") {
                let insert_at = sd_end + "</sheetData>".len();
                working = format!("{}{}{}", &working[..insert_at], mc_xml, &working[insert_at..]);
            }
        }
    }

    working
}

fn set_style_attr(tag: &str, sid: usize) -> String {
    if let Some(existing) = extract_attr(tag, "s") {
        tag.replacen(&format!(" s=\"{existing}\""), &format!(" s=\"{sid}\""), 1)
    } else if let Some(prefix) = tag.strip_suffix("/>") {
        format!("{prefix} s=\"{sid}\"/>")
    } else if let Some(prefix) = tag.strip_suffix('>') {
        format!("{prefix} s=\"{sid}\">")
    } else {
        tag.to_string()
    }
}

fn extract_attr(tag: &str, name: &str) -> Option<String> {
    let needle = format!(" {name}=\"");
    let start = tag.find(&needle)? + needle.len();
    let end = tag[start..].find('"')? + start;
    Some(tag[start..end].to_string())
}
