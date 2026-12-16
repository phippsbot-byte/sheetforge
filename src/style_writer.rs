use std::collections::BTreeMap;
use std::io::{Cursor, Read, Write};

use anyhow::Result;
use serde::Deserialize;
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

use crate::address::{parse_a1_coords, parse_range_ref};
use crate::xml_patch::inspect_zip_package;

/// Built-in board-ready style indices written into xl/styles.xml for newly created workbooks.
///  0 = general
///  1 = header (bold white on dark navy #0F172A, centered)
///  2 = currency ($#,##0;($#,##0);"-")
///  3 = percent (0.0%)
///  4 = integer (#,##0;(#,##0);"-")
///  5 = decimal (#,##0.00;(#,##0.00);"-")
///  6 = total / total_label (bold #0F172A, #F1F5F9 fill, top thin + bottom double)
///  7 = total_currency (bold currency, #F1F5F9 fill, top thin + bottom double)
///  8 = banner (bold white 13pt on #0F172A, centered)
///  9 = subtitle (italic #1E3A8A 10pt on #DBEAFE, centered)
/// 10 = section (bold white 11pt on #1E3A8A, centered)
/// 11 = subtotal / subtotal_label (bold #0F172A, #F1F5F9 fill, top thin + bottom thin)
/// 12 = subtotal_currency (bold currency, #F1F5F9 fill, top thin + bottom thin)
/// 13 = highlight / highlight_label (bold #065F46, #ECFDF5 fill, top thin + bottom double)
/// 14 = highlight_currency (bold #065F46 currency, #ECFDF5 fill, top thin + bottom double)
/// 15 = highlight_percent (bold #065F46 percent, #ECFDF5 fill, top thin + bottom double)
/// 16 = input (Wall Street blue #1D4ED8 on #EFF6FF)
/// 17 = input_currency (Wall Street blue currency on #EFF6FF)
/// 18 = input_percent (Wall Street blue percent on #EFF6FF)
/// 19 = total_percent (bold percent, #F1F5F9 fill, top thin + bottom double)
/// 20 = section_left (bold white 11pt on #1E3A8A, left-aligned)
#[derive(Debug, Clone, Default, Deserialize)]
pub struct SheetStyleSpec {
    /// Style row 1 as a bold navy header row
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
    /// Map of A1 range or single cell (e.g. "B2:F6", "A1:F1") -> style name:
    /// general | header | banner | subtitle | section | section_left |
    /// currency | percent | integer | decimal |
    /// subtotal | subtotal_currency | total | total_currency | total_percent |
    /// highlight | highlight_currency | highlight_percent |
    /// input | input_currency | input_percent
    #[serde(default)]
    pub formats: BTreeMap<String, String>,
    /// Optional explicit column widths (e.g. {"A": 24.0, "B": 15.0})
    #[serde(default)]
    pub col_widths: BTreeMap<String, f64>,
}

const STYLES_XML: &str = r##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="4">
    <numFmt numFmtId="164" formatCode="$#,##0;($#,##0);&quot;-&quot;"/>
    <numFmt numFmtId="165" formatCode="0.0%"/>
    <numFmt numFmtId="166" formatCode="#,##0;(#,##0);&quot;-&quot;"/>
    <numFmt numFmtId="167" formatCode="#,##0.00;(#,##0.00);&quot;-&quot;"/>
  </numFmts>
  <fonts count="7">
    <font><sz val="11"/><color rgb="FF1E293B"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
    <font><b/><sz val="13"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><i/><sz val="10"/><color rgb="FF1E3A8A"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF065F46"/><name val="Calibri"/></font>
    <font><sz val="11"/><color rgb="FF1D4ED8"/><name val="Calibri"/></font>
  </fonts>
  <fills count="8">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF0F172A"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFDBEAFE"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1E3A8A"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFECFDF5"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEFF6FF"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="3">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border><left/><right/><top style="thin"><color rgb="FF334155"/></top><bottom style="double"><color rgb="FF0F172A"/></bottom><diagonal/></border>
    <border><left/><right/><top style="thin"><color rgb="FF334155"/></top><bottom style="thin"><color rgb="FF334155"/></bottom><diagonal/></border>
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
</styleSheet>"##;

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

/// Apply board-ready styles, merged headers, number formats, column widths, and frozen panes onto an XLSX package.
pub fn apply_create_styles(
    xlsx_bytes: &[u8],
    sheet_styles: &BTreeMap<String, SheetStyleSpec>,
    col_content_widths: &BTreeMap<String, BTreeMap<u32, usize>>,
) -> Result<Vec<u8>> {
    if sheet_styles.is_empty() {
        return Ok(xlsx_bytes.to_vec());
    }

    let inv = inspect_zip_package(xlsx_bytes)?;
    let path_to_sheet: BTreeMap<String, String> = inv
        .sheet_xml_paths
        .iter()
        .map(|(k, v)| (v.clone(), k.clone()))
        .collect();

    let mut archive = ZipArchive::new(Cursor::new(xlsx_bytes))?;
    let mut has_styles_part = false;
    for i in 0..archive.len() {
        if archive.by_index(i)?.name() == "xl/styles.xml" {
            has_styles_part = true;
            break;
        }
    }

    let mut out_buf = Vec::with_capacity(xlsx_bytes.len() + 8192);
    {
        let mut writer = ZipWriter::new(Cursor::new(&mut out_buf));
        let opts = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);

        for i in 0..archive.len() {
            let mut file = archive.by_index(i)?;
            let name = file.name().to_string();

            if name == "xl/styles.xml" {
                writer.start_file(&name, opts)?;
                writer.write_all(STYLES_XML.as_bytes())?;
                continue;
            }

            if !has_styles_part && name == "[Content_Types].xml" {
                let mut xml = String::new();
                file.read_to_string(&mut xml)?;
                if !xml.contains("/xl/styles.xml") {
                    xml = xml.replace(
                        "</Types>",
                        r#"<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>"#,
                    );
                }
                writer.start_file(&name, opts)?;
                writer.write_all(xml.as_bytes())?;
                continue;
            }

            if !has_styles_part && name == "xl/_rels/workbook.xml.rels" {
                let mut xml = String::new();
                file.read_to_string(&mut xml)?;
                if !xml.contains("styles.xml") {
                    xml = xml.replace(
                        "</Relationships>",
                        r#"<Relationship Id="rIdStyles99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#,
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
            writer.write_all(STYLES_XML.as_bytes())?;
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
    // Expand format ranges into (row, col) -> style_id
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

    // 2. Inject <sheetViews> frozen pane if requested (`freeze_row` overrides `freeze_header`)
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
