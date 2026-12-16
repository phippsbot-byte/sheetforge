use std::collections::{BTreeMap, HashMap};
use std::io::{Cursor, Read, Write};

use anyhow::{Context, Result, bail};
use quick_xml::Reader;
use quick_xml::events::Event;
use serde::Serialize;
use sha2::{Digest, Sha256};
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

use crate::address::{format_a1, parse_a1_coords};

pub fn sha256_hex(bytes: &[u8]) -> String {
    let digest = Sha256::digest(bytes);
    let mut out = String::with_capacity(64);
    for b in digest {
        out.push_str(&format!("{b:02x}"));
    }
    out
}

#[derive(Debug, Clone, Serialize)]
pub struct NamedRangeInfo {
    pub name: String,
    pub refers_to: String,
    pub hidden: bool,
}

#[derive(Debug, Clone, Serialize, Default)]
pub struct CalcPropsInfo {
    pub calc_mode: Option<String>,
    pub iterate: bool,
    pub full_calc_on_load: bool,
}

#[derive(Debug, Clone, Serialize, Default)]
pub struct PackageInventory {
    pub total_parts: usize,
    pub charts: usize,
    pub pivots: usize,
    pub macros: bool,
    pub comments: usize,
    pub tables: usize,
    pub drawings: usize,
    pub media: usize,
    pub external_links: usize,
    pub data_validations: usize,
    pub hidden_sheets: Vec<String>,
    pub named_ranges: Vec<NamedRangeInfo>,
    pub calc_props: Option<CalcPropsInfo>,
    #[serde(skip_serializing)]
    pub sheet_xml_paths: BTreeMap<String, String>,
}

#[derive(Debug, Clone, Serialize)]
pub struct PreservationReceipt {
    pub total_parts: usize,
    pub identical_parts: usize,
    pub modified_parts: Vec<String>,
    pub added_parts: Vec<String>,
    pub removed_parts: Vec<String>,
}

#[derive(Debug, Clone)]
pub struct XmlCellMeta {
    pub cached_value: Option<String>,
    pub style_idx: Option<usize>,
}

#[derive(Debug, Clone, Default)]
pub struct SheetXmlInfo {
    pub cells: BTreeMap<(u32, u32), XmlCellMeta>,
    /// 1-based column index -> Excel character width
    pub col_widths: BTreeMap<u32, f64>,
    /// 1-based row index -> Excel row height in points
    pub row_heights: BTreeMap<u32, f64>,
    /// Merged cell rectangles (r1, c1, r2, c2) 1-based inclusive
    pub merged_ranges: Vec<(u32, u32, u32, u32)>,
}

pub fn inspect_zip_package(bytes: &[u8]) -> Result<PackageInventory> {
    let mut archive = ZipArchive::new(Cursor::new(bytes))
        .context("failed to open XLSX/XLSM as ZIP package")?;

    let mut inv = PackageInventory {
        total_parts: archive.len(),
        ..Default::default()
    };

    for i in 0..archive.len() {
        let file = archive.by_index(i)?;
        let name = file.name().to_string();
        if name.starts_with("xl/charts/chart") && name.ends_with(".xml") {
            inv.charts += 1;
        } else if name.starts_with("xl/pivotTables/") && name.ends_with(".xml") {
            inv.pivots += 1;
        } else if name == "xl/vbaProject.bin" {
            inv.macros = true;
        } else if (name.starts_with("xl/comments") || name.starts_with("xl/threadedComments/"))
            && name.ends_with(".xml")
        {
            inv.comments += 1;
        } else if name.starts_with("xl/tables/") && name.ends_with(".xml") {
            inv.tables += 1;
        } else if name.starts_with("xl/drawings/") && name.ends_with(".xml") {
            inv.drawings += 1;
        } else if name.starts_with("xl/media/") {
            inv.media += 1;
        } else if name.starts_with("xl/externalLinks/") && name.ends_with(".xml") {
            inv.external_links += 1;
        }
    }

    inv.sheet_xml_paths = map_sheet_names_to_paths(&mut archive)?;
    enrich_workbook_metadata(&mut archive, &mut inv);
    Ok(inv)
}

fn enrich_workbook_metadata(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    inv: &mut PackageInventory,
) {
    if let Ok(wb_xml) = read_zip_string(archive, "xl/workbook.xml") {
        let mut reader = Reader::from_str(&wb_xml);
        let mut buf = Vec::new();
        let mut in_defined_name = false;
        let mut cur_dn_name = String::new();
        let mut cur_dn_val = String::new();
        let mut cur_dn_hidden = false;

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Empty(e)) => match e.local_name().as_ref() {
                    b"sheet" => {
                        let mut sname = None;
                        let mut state = None;
                        for attr in e.attributes().flatten() {
                            match attr.key.as_ref() {
                                b"name" => sname = attr.unescape_value().ok().map(|s| s.into_owned()),
                                b"state" => state = attr.unescape_value().ok().map(|s| s.into_owned()),
                                _ => {}
                            }
                        }
                        if let (Some(n), Some(st)) = (sname, state)
                            && (st == "hidden" || st == "veryHidden")
                        {
                            inv.hidden_sheets.push(format!("{n} ({st})"));
                        }
                    }
                    b"calcPr" => {
                        let mut cp = CalcPropsInfo::default();
                        for attr in e.attributes().flatten() {
                            match attr.key.as_ref() {
                                b"calcMode" => cp.calc_mode = attr.unescape_value().ok().map(|s| s.into_owned()),
                                b"iterate" => cp.iterate = attr.unescape_value().ok().as_deref() == Some("1"),
                                b"fullCalcOnLoad" => cp.full_calc_on_load = attr.unescape_value().ok().as_deref() == Some("1"),
                                _ => {}
                            }
                        }
                        inv.calc_props = Some(cp);
                    }
                    _ => {}
                },
                Ok(Event::Start(e)) => match e.local_name().as_ref() {
                    b"definedName" => {
                        in_defined_name = true;
                        cur_dn_name.clear();
                        cur_dn_val.clear();
                        cur_dn_hidden = false;
                        for attr in e.attributes().flatten() {
                            match attr.key.as_ref() {
                                b"name" => {
                                    if let Ok(v) = attr.unescape_value() {
                                        cur_dn_name = v.into_owned();
                                    }
                                }
                                b"hidden" => {
                                    if let Ok(v) = attr.unescape_value() {
                                        cur_dn_hidden = v == "1" || v.eq_ignore_ascii_case("true");
                                    }
                                }
                                _ => {}
                            }
                        }
                    }
                    b"sheet" => {
                        let mut sname = None;
                        let mut state = None;
                        for attr in e.attributes().flatten() {
                            match attr.key.as_ref() {
                                b"name" => sname = attr.unescape_value().ok().map(|s| s.into_owned()),
                                b"state" => state = attr.unescape_value().ok().map(|s| s.into_owned()),
                                _ => {}
                            }
                        }
                        if let (Some(n), Some(st)) = (sname, state)
                            && (st == "hidden" || st == "veryHidden")
                        {
                            inv.hidden_sheets.push(format!("{n} ({st})"));
                        }
                    }
                    b"calcPr" => {
                        let mut cp = CalcPropsInfo::default();
                        for attr in e.attributes().flatten() {
                            match attr.key.as_ref() {
                                b"calcMode" => cp.calc_mode = attr.unescape_value().ok().map(|s| s.into_owned()),
                                b"iterate" => cp.iterate = attr.unescape_value().ok().as_deref() == Some("1"),
                                b"fullCalcOnLoad" => cp.full_calc_on_load = attr.unescape_value().ok().as_deref() == Some("1"),
                                _ => {}
                            }
                        }
                        inv.calc_props = Some(cp);
                    }
                    _ => {}
                },
                Ok(Event::Text(e)) if in_defined_name => {
                    if let Ok(t) = e.unescape() {
                        cur_dn_val.push_str(&t);
                    }
                }
                Ok(Event::End(e)) if e.local_name().as_ref() == b"definedName" => {
                    in_defined_name = false;
                    if !cur_dn_name.is_empty() {
                        inv.named_ranges.push(NamedRangeInfo {
                            name: cur_dn_name.clone(),
                            refers_to: cur_dn_val.trim().to_string(),
                            hidden: cur_dn_hidden,
                        });
                    }
                }
                Ok(Event::Eof) => break,
                Err(_) => break,
                _ => {}
            }
            buf.clear();
        }
    }

    // Count <dataValidation> and <x14:dataValidation> across worksheets
    let sheet_paths: Vec<String> = inv.sheet_xml_paths.values().cloned().collect();
    for sp in sheet_paths {
        if let Ok(xml) = read_zip_string(archive, &sp) {
            inv.data_validations += xml.matches("<dataValidation ").count();
            inv.data_validations += xml.matches("<x14:dataValidation").count();
        }
    }
}

fn read_zip_string(archive: &mut ZipArchive<Cursor<&[u8]>>, path: &str) -> Result<String> {
    let mut file = archive
        .by_name(path)
        .with_context(|| format!("missing ZIP part '{path}'"))?;
    let mut s = String::new();
    file.read_to_string(&mut s)?;
    Ok(s)
}

pub(crate) fn map_sheet_names_to_paths(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
) -> Result<BTreeMap<String, String>> {
    let mut result = BTreeMap::new();
    let Ok(wb_xml) = read_zip_string(archive, "xl/workbook.xml") else {
        return Ok(result);
    };
    let Ok(rels_xml) = read_zip_string(archive, "xl/_rels/workbook.xml.rels") else {
        return Ok(result);
    };

    // Parse rId -> Target
    let mut rid_to_target: HashMap<String, String> = HashMap::new();
    let mut reader = Reader::from_str(&rels_xml);
    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Empty(e)) | Ok(Event::Start(e)) => {
                if e.local_name().as_ref() == b"Relationship" {
                    let mut id = None;
                    let mut target = None;
                    for attr in e.attributes().flatten() {
                        match attr.key.as_ref() {
                            b"Id" => id = Some(attr.unescape_value()?.into_owned()),
                            b"Target" => target = Some(attr.unescape_value()?.into_owned()),
                            _ => {}
                        }
                    }
                    if let (Some(id), Some(target)) = (id, target) {
                        let normalized = if let Some(stripped) = target.strip_prefix('/') {
                            stripped.to_string()
                        } else if target.starts_with("xl/") {
                            target
                        } else {
                            format!("xl/{target}")
                        };
                        rid_to_target.insert(id, normalized);
                    }
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
        buf.clear();
    }

    // Parse <sheet name="..." r:id="..."/>
    let mut wb_reader = Reader::from_str(&wb_xml);
    buf.clear();
    loop {
        match wb_reader.read_event_into(&mut buf) {
            Ok(Event::Empty(e)) | Ok(Event::Start(e)) => {
                if e.local_name().as_ref() == b"sheet" {
                    let mut name = None;
                    let mut rid = None;
                    for attr in e.attributes().flatten() {
                        let key = attr.key.as_ref();
                        if key == b"name" {
                            name = Some(attr.unescape_value()?.into_owned());
                        } else if key == b"r:id" || key.ends_with(b":id") {
                            rid = Some(attr.unescape_value()?.into_owned());
                        }
                    }
                    if let (Some(name), Some(rid)) = (name, rid)
                        && let Some(target) = rid_to_target.get(&rid)
                    {
                        result.insert(name, target.clone());
                    }
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
        buf.clear();
    }

    Ok(result)
}

pub fn read_shared_strings(archive: &mut ZipArchive<Cursor<&[u8]>>) -> Vec<String> {
    let Ok(xml) = read_zip_string(archive, "xl/sharedStrings.xml") else {
        return Vec::new();
    };
    let mut strings = Vec::new();
    let mut reader = Reader::from_str(&xml);
    let mut buf = Vec::new();
    let mut in_si = false;
    let mut in_t = false;
    let mut current = String::new();
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => match e.local_name().as_ref() {
                b"si" => {
                    in_si = true;
                    current.clear();
                }
                b"t" if in_si => in_t = true,
                _ => {}
            },
            Ok(Event::Text(e)) if in_si && in_t => {
                if let Ok(t) = e.unescape() {
                    current.push_str(&t);
                }
            }
            Ok(Event::End(e)) => match e.local_name().as_ref() {
                b"t" => in_t = false,
                b"si" => {
                    in_si = false;
                    strings.push(std::mem::take(&mut current));
                }
                _ => {}
            },
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    strings
}

pub fn parse_all_sheets_xml_meta(bytes: &[u8]) -> Result<BTreeMap<String, SheetXmlInfo>> {
    let mut archive = ZipArchive::new(Cursor::new(bytes))?;
    let sheet_paths = map_sheet_names_to_paths(&mut archive)?;
    let shared_strings = read_shared_strings(&mut archive);
    let mut out = BTreeMap::new();

    for (sheet_name, path) in sheet_paths {
        let Ok(xml) = read_zip_string(&mut archive, &path) else {
            continue;
        };
        let info = parse_sheet_xml(&xml, &shared_strings);
        out.insert(sheet_name, info);
    }
    Ok(out)
}

fn parse_sheet_xml(xml: &str, shared_strings: &[String]) -> SheetXmlInfo {
    let mut info = SheetXmlInfo::default();
    let mut reader = Reader::from_str(xml);
    let mut buf = Vec::new();

    let mut cur_coord: Option<(u32, u32)> = None;
    let mut cur_type: Option<String> = None;
    let mut cur_style: Option<usize> = None;
    let mut cur_formula: Option<String> = None;
    let mut cur_val: Option<String> = None;
    let mut in_f = false;
    let mut in_v = false;
    let mut in_is_t = false;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Empty(e)) => {
                let name = e.local_name();
                if name.as_ref() == b"col" {
                    let mut min_c = None;
                    let mut max_c = None;
                    let mut width = None;
                    for attr in e.attributes().flatten() {
                        match attr.key.as_ref() {
                            b"min" => min_c = attr.unescape_value().ok().and_then(|s| s.parse::<u32>().ok()),
                            b"max" => max_c = attr.unescape_value().ok().and_then(|s| s.parse::<u32>().ok()),
                            b"width" => width = attr.unescape_value().ok().and_then(|s| s.parse::<f64>().ok()),
                            _ => {}
                        }
                    }
                    if let (Some(lo), Some(hi), Some(w)) = (min_c, max_c, width) {
                        for c in lo..=hi.min(lo + 256) {
                            info.col_widths.insert(c, w);
                        }
                    }
                } else if name.as_ref() == b"mergeCell" {
                    for attr in e.attributes().flatten() {
                        if attr.key.as_ref() == b"ref"
                            && let Ok(v) = attr.unescape_value()
                            && let Some((lhs, rhs)) = v.split_once(':')
                            && let (Ok((r1, c1)), Ok((r2, c2))) =
                                (parse_a1_coords(lhs), parse_a1_coords(rhs))
                        {
                            info.merged_ranges.push((r1.min(r2), c1.min(c2), r1.max(r2), c1.max(c2)));
                        }
                    }
                } else if name.as_ref() == b"c" {
                    let mut coord = None;
                    let mut style = None;
                    for attr in e.attributes().flatten() {
                        match attr.key.as_ref() {
                            b"r" => {
                                if let Ok(v) = attr.unescape_value()
                                    && let Ok(c) = parse_a1_coords(&v)
                                {
                                    coord = Some(c);
                                }
                            }
                            b"s" => {
                                if let Ok(v) = attr.unescape_value()
                                    && let Ok(idx) = v.parse::<usize>()
                                {
                                    style = Some(idx);
                                }
                            }
                            _ => {}
                        }
                    }
                    if let (Some(c), Some(s)) = (coord, style) {
                        info.cells.entry(c).or_insert(XmlCellMeta {
                            cached_value: None,
                            style_idx: Some(s),
                        });
                    }
                }
            }
            Ok(Event::Start(e)) => {
                let name = e.local_name();
                match name.as_ref() {
                    b"row" => {
                        let mut r_idx = None;
                        let mut ht = None;
                        for attr in e.attributes().flatten() {
                            match attr.key.as_ref() {
                                b"r" => {
                                    r_idx = attr
                                        .unescape_value()
                                        .ok()
                                        .and_then(|s| s.parse::<u32>().ok());
                                }
                                b"ht" => {
                                    ht = attr
                                        .unescape_value()
                                        .ok()
                                        .and_then(|s| s.parse::<f64>().ok());
                                }
                                _ => {}
                            }
                        }
                        if let (Some(r), Some(h)) = (r_idx, ht)
                            && h > 0.0
                        {
                            info.row_heights.insert(r, h);
                        }
                    }
                    b"c" => {
                        cur_coord = None;
                        cur_type = None;
                        cur_style = None;
                        cur_formula = None;
                        cur_val = None;
                        for attr in e.attributes().flatten() {
                            match attr.key.as_ref() {
                                b"r" => {
                                    if let Ok(v) = attr.unescape_value()
                                        && let Ok(coords) = parse_a1_coords(&v)
                                    {
                                        cur_coord = Some(coords);
                                    }
                                }
                                b"t" => {
                                    if let Ok(v) = attr.unescape_value() {
                                        cur_type = Some(v.into_owned());
                                    }
                                }
                                b"s" => {
                                    if let Ok(v) = attr.unescape_value()
                                        && let Ok(idx) = v.parse::<usize>()
                                    {
                                        cur_style = Some(idx);
                                    }
                                }
                                _ => {}
                            }
                        }
                    }
                    b"f" if cur_coord.is_some() => {
                        in_f = true;
                        cur_formula = Some(String::new());
                    }
                    b"v" if cur_coord.is_some() => {
                        in_v = true;
                        cur_val = Some(String::new());
                    }
                    b"t" if cur_coord.is_some() && cur_type.as_deref() == Some("inlineStr") => {
                        in_is_t = true;
                        if cur_val.is_none() {
                            cur_val = Some(String::new());
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Text(e)) => {
                if let Ok(text) = e.unescape() {
                    if in_f {
                        if let Some(f) = cur_formula.as_mut() {
                            f.push_str(&text);
                        }
                    } else if in_v || in_is_t {
                        if let Some(v) = cur_val.as_mut() {
                            v.push_str(&text);
                        }
                    }
                }
            }
            Ok(Event::End(e)) => {
                let name = e.local_name();
                match name.as_ref() {
                    b"f" => in_f = false,
                    b"v" => in_v = false,
                    b"t" => in_is_t = false,
                    b"c" => {
                        if let Some(coord) = cur_coord.take() {
                            let resolved_val = match (cur_type.as_deref(), cur_val.take()) {
                                (Some("s"), Some(idx_str)) => idx_str
                                    .parse::<usize>()
                                    .ok()
                                    .and_then(|i| shared_strings.get(i).cloned()),
                                (_, v) => v,
                            };
                            info.cells.insert(
                                coord,
                                XmlCellMeta {
                                    cached_value: resolved_val,
                                    style_idx: cur_style.take(),
                                },
                            );
                            let _ = (cur_formula.take(), cur_type.take());
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
        buf.clear();
    }

    info
}

fn xml_escape(s: &str) -> String {
    s.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
        .replace('\'', "&apos;")
}

#[derive(Debug, Clone)]
pub enum RawXmlValue {
    Number(f64),
    Text(String),
    Bool(bool),
    Formula(String),
    Clear,
}

#[derive(Debug, Clone)]
pub struct RawXmlEdit {
    pub sheet: String,
    pub row: u32,
    pub col: u32,
    pub value: RawXmlValue,
}

/// Surgically patch values and/or formulas directly into OOXML worksheet parts WITHOUT invoking
/// any calculation engine. Every untouched ZIP entry is copied byte-for-byte via `raw_copy_file`.
/// Optionally marks `fullCalcOnLoad="1"` in `xl/workbook.xml` so Excel recalculates on open.
pub fn inject_raw_edits_lossless(
    bytes: &[u8],
    edits: &[RawXmlEdit],
    mark_full_calc_on_load: bool,
) -> Result<Vec<u8>> {
    if edits.is_empty() {
        return Ok(bytes.to_vec());
    }

    let inv = inspect_zip_package(bytes)?;
    let mut edits_by_path: BTreeMap<String, Vec<&RawXmlEdit>> = BTreeMap::new();
    let mut any_formula = false;

    for e in edits {
        let Some(path) = inv.sheet_xml_paths.get(&e.sheet) else {
            bail!("sheet '{}' not found in workbook package", e.sheet);
        };
        if matches!(e.value, RawXmlValue::Formula(_)) {
            any_formula = true;
        }
        edits_by_path.entry(path.clone()).or_default().push(e);
    }

    let mut archive = ZipArchive::new(Cursor::new(bytes))?;
    let mut out_buf = Vec::with_capacity(bytes.len() + 4096);
    {
        let mut writer = ZipWriter::new(Cursor::new(&mut out_buf));
        let options =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);

        for i in 0..archive.len() {
            let mut file = archive.by_index(i)?;
            let name = file.name().to_string();

            if let Some(sheet_edits) = edits_by_path.get(&name) {
                let mut xml = String::new();
                file.read_to_string(&mut xml)?;
                let mut current = xml;
                for ed in sheet_edits {
                    let a1 = format_a1(ed.row, ed.col);
                    current = upsert_raw_cell_in_sheet_xml(&current, ed.row, ed.col, &a1, &ed.value)?;
                    if !matches!(ed.value, RawXmlValue::Clear) {
                        current = expand_dimension_ref(&current, ed.row, ed.col);
                    }
                }
                writer.start_file(&name, options)?;
                writer.write_all(current.as_bytes())?;
            } else if mark_full_calc_on_load && name == "xl/workbook.xml" {
                let mut xml = String::new();
                file.read_to_string(&mut xml)?;
                let updated = set_full_calc_on_load(&xml);
                writer.start_file(&name, options)?;
                writer.write_all(updated.as_bytes())?;
            } else if any_formula && name == "xl/calcChain.xml" {
                continue;
            } else {
                writer.raw_copy_file(file)?;
            }
        }
        writer.finish()?;
    }

    Ok(out_buf)
}

fn set_full_calc_on_load(wb_xml: &str) -> String {
    if let Some(pos) = wb_xml.find("<calcPr") {
        let Some(gt_rel) = wb_xml[pos..].find('>') else {
            return wb_xml.to_string();
        };
        let end = pos + gt_rel;
        let tag = &wb_xml[pos..=end];
        if tag.contains("fullCalcOnLoad=\"1\"") {
            return wb_xml.to_string();
        }
        let new_tag = if let Some(existing) = extract_attr(tag, "fullCalcOnLoad") {
            tag.replacen(
                &format!("fullCalcOnLoad=\"{existing}\""),
                "fullCalcOnLoad=\"1\"",
                1,
            )
        } else if let Some(prefix) = tag.strip_suffix("/>") {
            format!("{prefix} fullCalcOnLoad=\"1\"/>")
        } else if let Some(prefix) = tag.strip_suffix('>') {
            format!("{prefix} fullCalcOnLoad=\"1\">")
        } else {
            tag.to_string()
        };
        let mut out = String::with_capacity(wb_xml.len() + 24);
        out.push_str(&wb_xml[..pos]);
        out.push_str(&new_tag);
        out.push_str(&wb_xml[end + 1..]);
        out
    } else if let Some(close) = wb_xml.rfind("</workbook>") {
        let mut out = String::with_capacity(wb_xml.len() + 48);
        out.push_str(&wb_xml[..close]);
        out.push_str(r#"<calcPr calcId="191029" fullCalcOnLoad="1"/>"#);
        out.push_str(&wb_xml[close..]);
        out
    } else {
        wb_xml.to_string()
    }
}

fn format_raw_cell_xml(a1: &str, style_attr: &str, val: &RawXmlValue) -> String {
    match val {
        RawXmlValue::Number(n) => {
            let ns = if n.fract() == 0.0 && n.abs() < 1e15 {
                format!("{:.0}", n)
            } else {
                format!("{n}")
            };
            format!("<c r=\"{a1}\"{style_attr}><v>{ns}</v></c>")
        }
        RawXmlValue::Text(s) => {
            let esc = xml_escape(s);
            format!("<c r=\"{a1}\"{style_attr} t=\"inlineStr\"><is><t>{esc}</t></is></c>")
        }
        RawXmlValue::Bool(b) => {
            let bv = if *b { "1" } else { "0" };
            format!("<c r=\"{a1}\"{style_attr} t=\"b\"><v>{bv}</v></c>")
        }
        RawXmlValue::Formula(f) => {
            let clean = f.strip_prefix('=').unwrap_or(f);
            let esc = xml_escape(clean);
            format!("<c r=\"{a1}\"{style_attr}><f>{esc}</f></c>")
        }
        RawXmlValue::Clear => {
            if style_attr.is_empty() {
                String::new()
            } else {
                format!("<c r=\"{a1}\"{style_attr}/>")
            }
        }
    }
}

fn upsert_raw_cell_in_sheet_xml(
    xml: &str,
    row: u32,
    col: u32,
    a1: &str,
    val: &RawXmlValue,
) -> Result<String> {
    let marker = format!("r=\"{a1}\"");

    // Case 1: existing cell
    if let Some(pos) = xml.find(&marker) {
        let c_start = xml[..pos]
            .rfind("<c ")
            .or_else(|| xml[..pos].rfind("<c\t"))
            .ok_or_else(|| anyhow::anyhow!("malformed cell tag for {a1}"))?;
        let tag_end = xml[c_start..]
            .find('>')
            .ok_or_else(|| anyhow::anyhow!("unterminated <c> tag for {a1}"))?
            + c_start;
        let open_tag = &xml[c_start..=tag_end];
        let style_attr = extract_attr(open_tag, "s")
            .map(|s| format!(" s=\"{s}\""))
            .unwrap_or_default();

        let cell_end = if open_tag.ends_with("/>") {
            tag_end + 1
        } else {
            let close_rel = xml[tag_end + 1..]
                .find("</c>")
                .ok_or_else(|| anyhow::anyhow!("unterminated </c> for {a1}"))?;
            tag_end + 1 + close_rel + 4
        };

        let replacement = format_raw_cell_xml(a1, &style_attr, val);
        let mut out = String::with_capacity(xml.len() + replacement.len());
        out.push_str(&xml[..c_start]);
        out.push_str(&replacement);
        out.push_str(&xml[cell_end..]);
        return Ok(out);
    }

    if matches!(val, RawXmlValue::Clear) {
        return Ok(xml.to_string());
    }

    let new_cell = format_raw_cell_xml(a1, "", val);

    // Case 2: row exists
    let row_marker = format!("<row r=\"{row}\"");
    if let Some(row_start) = xml.find(&row_marker) {
        let row_tag_end = xml[row_start..]
            .find('>')
            .ok_or_else(|| anyhow::anyhow!("unterminated <row> tag for row {row}"))?
            + row_start;
        if xml[row_start..=row_tag_end].ends_with("/>") {
            let open_without_slash = &xml[row_start..row_tag_end - 1];
            let mut out = String::with_capacity(xml.len() + new_cell.len() + 16);
            out.push_str(&xml[..row_start]);
            out.push_str(open_without_slash);
            out.push('>');
            out.push_str(&new_cell);
            out.push_str("</row>");
            out.push_str(&xml[row_tag_end + 1..]);
            return Ok(out);
        }

        let row_close_rel = xml[row_tag_end + 1..]
            .find("</row>")
            .ok_or_else(|| anyhow::anyhow!("unterminated </row> for row {row}"))?;
        let row_close = row_tag_end + 1 + row_close_rel;
        let row_body = &xml[row_tag_end + 1..row_close];

        let mut insert_offset = row_body.len();
        let mut scan = 0;
        while let Some(rel) = row_body[scan..].find("<c ") {
            let abs = scan + rel;
            if let Some(gt) = row_body[abs..].find('>') {
                let tag = &row_body[abs..=abs + gt];
                if let Some(existing_r) = extract_attr(tag, "r")
                    && let Ok((_, existing_col)) = parse_a1_coords(&existing_r)
                    && existing_col > col
                {
                    insert_offset = abs;
                    break;
                }
                scan = abs + gt + 1;
            } else {
                break;
            }
        }

        let split_at = row_tag_end + 1 + insert_offset;
        let mut out = String::with_capacity(xml.len() + new_cell.len());
        out.push_str(&xml[..split_at]);
        out.push_str(&new_cell);
        out.push_str(&xml[split_at..]);
        return Ok(out);
    }

    // Case 3: insert new row in sorted order
    let new_row = format!("<row r=\"{row}\">{new_cell}</row>");
    if let Some(sd_empty) = xml.find("<sheetData/>") {
        let mut out = String::with_capacity(xml.len() + new_row.len() + 32);
        out.push_str(&xml[..sd_empty]);
        out.push_str("<sheetData>");
        out.push_str(&new_row);
        out.push_str("</sheetData>");
        out.push_str(&xml[sd_empty + "<sheetData/>".len()..]);
        return Ok(out);
    }

    let sd_open = xml
        .find("<sheetData>")
        .ok_or_else(|| anyhow::anyhow!("missing <sheetData> in worksheet XML"))?;
    let sd_body_start = sd_open + "<sheetData>".len();
    let sd_close = xml[sd_body_start..]
        .find("</sheetData>")
        .ok_or_else(|| anyhow::anyhow!("missing </sheetData> in worksheet XML"))?
        + sd_body_start;
    let sd_body = &xml[sd_body_start..sd_close];

    let mut insert_offset = sd_body.len();
    let mut scan = 0;
    while let Some(rel) = sd_body[scan..].find("<row ") {
        let abs = scan + rel;
        if let Some(gt) = sd_body[abs..].find('>') {
            let tag = &sd_body[abs..=abs + gt];
            if let Some(existing_r) = extract_attr(tag, "r")
                && let Ok(existing_row) = existing_r.parse::<u32>()
                && existing_row > row
            {
                insert_offset = abs;
                break;
            }
            scan = abs + gt + 1;
        } else {
            break;
        }
    }

    let split_at = sd_body_start + insert_offset;
    let mut out = String::with_capacity(xml.len() + new_row.len());
    out.push_str(&xml[..split_at]);
    out.push_str(&new_row);
    out.push_str(&xml[split_at..]);
    Ok(out)
}

/// Surgically inject or replace formula cells inside worksheet XML parts while copying every
/// untouched ZIP entry byte-for-byte via `raw_copy_file`.
pub fn inject_formula_edits_lossless(
    bytes: &[u8],
    edits: &[(String, u32, u32, String)],
) -> Result<Vec<u8>> {
    if edits.is_empty() {
        return Ok(bytes.to_vec());
    }

    let inv = inspect_zip_package(bytes)?;
    let mut edits_by_path: BTreeMap<String, Vec<(u32, u32, String)>> = BTreeMap::new();

    for (sheet, row, col, formula) in edits {
        let Some(path) = inv.sheet_xml_paths.get(sheet) else {
            bail!("sheet '{sheet}' not found in workbook package");
        };
        let clean_formula = formula.strip_prefix('=').unwrap_or(formula).to_string();
        edits_by_path
            .entry(path.clone())
            .or_default()
            .push((*row, *col, clean_formula));
    }

    let mut archive = ZipArchive::new(Cursor::new(bytes))?;
    let mut out_buf = Vec::with_capacity(bytes.len() + 4096);
    {
        let mut writer = ZipWriter::new(Cursor::new(&mut out_buf));
        for i in 0..archive.len() {
            let mut file = archive.by_index(i)?;
            let name = file.name().to_string();
            if let Some(sheet_edits) = edits_by_path.get(&name) {
                let mut xml = String::new();
                file.read_to_string(&mut xml)?;
                let patched = patch_worksheet_xml_formulas(&xml, sheet_edits)?;
                let options = SimpleFileOptions::default()
                    .compression_method(zip::CompressionMethod::Deflated);
                writer.start_file(&name, options)?;
                writer.write_all(patched.as_bytes())?;
            } else if name == "xl/calcChain.xml" {
                // Drop stale calcChain so Excel rebuilds it cleanly without warning on new formulas
                continue;
            } else {
                writer.raw_copy_file(file)?;
            }
        }
        writer.finish()?;
    }

    Ok(out_buf)
}

fn patch_worksheet_xml_formulas(
    xml: &str,
    edits: &[(u32, u32, String)],
) -> Result<String> {
    let mut current = xml.to_string();
    for (row, col, formula) in edits {
        let a1 = format_a1(*row, *col);
        let escaped_f = xml_escape(formula);
        current = upsert_cell_formula_in_sheet_xml(&current, *row, *col, &a1, &escaped_f)?;
        current = expand_dimension_ref(&current, *row, *col);
    }
    Ok(current)
}

fn expand_dimension_ref(xml: &str, row: u32, col: u32) -> String {
    let Some(dim_pos) = xml.find("<dimension ") else {
        return xml.to_string();
    };
    let Some(gt_rel) = xml[dim_pos..].find('>') else {
        return xml.to_string();
    };
    let dim_tag = &xml[dim_pos..=dim_pos + gt_rel];
    let Some(ref_val) = extract_attr(dim_tag, "ref") else {
        return xml.to_string();
    };

    let (r1, c1, r2, c2) = if let Some((a, b)) = ref_val.split_once(':') {
        let (Ok((ar, ac)), Ok((br, bc))) = (parse_a1_coords(a), parse_a1_coords(b)) else {
            return xml.to_string();
        };
        (ar.min(br), ac.min(bc), ar.max(br), ac.max(bc))
    } else if let Ok((r, c)) = parse_a1_coords(&ref_val) {
        (r, c, r, c)
    } else {
        return xml.to_string();
    };

    let nr1 = r1.min(row);
    let nc1 = c1.min(col);
    let nr2 = r2.max(row);
    let nc2 = c2.max(col);
    if (nr1, nc1, nr2, nc2) == (r1, c1, r2, c2) {
        return xml.to_string();
    }

    let new_ref = format!("{}:{}", format_a1(nr1, nc1), format_a1(nr2, nc2));
    let old_attr = format!("ref=\"{ref_val}\"");
    let new_attr = format!("ref=\"{new_ref}\"");
    let new_tag = dim_tag.replacen(&old_attr, &new_attr, 1);

    let mut out = String::with_capacity(xml.len() + 16);
    out.push_str(&xml[..dim_pos]);
    out.push_str(&new_tag);
    out.push_str(&xml[dim_pos + gt_rel + 1..]);
    out
}

fn upsert_cell_formula_in_sheet_xml(
    xml: &str,
    row: u32,
    col: u32,
    a1: &str,
    escaped_formula: &str,
) -> Result<String> {
    let marker = format!("r=\"{a1}\"");

    // Case 1: existing cell <c ... r="A1" ...>...</c> or <c ... r="A1" .../>
    if let Some(pos) = xml.find(&marker) {
        // Walk backwards to find '<c '
        let c_start = xml[..pos]
            .rfind("<c ")
            .or_else(|| xml[..pos].rfind("<c\t"))
            .ok_or_else(|| anyhow::anyhow!("malformed cell tag for {a1}"))?;
        let tag_end = xml[c_start..]
            .find('>')
            .ok_or_else(|| anyhow::anyhow!("unterminated <c> tag for {a1}"))?
            + c_start;
        let open_tag = &xml[c_start..=tag_end];
        let style_attr = extract_attr(open_tag, "s")
            .map(|s| format!(" s=\"{s}\""))
            .unwrap_or_default();

        let cell_end = if open_tag.ends_with("/>") {
            tag_end + 1
        } else {
            let close_rel = xml[tag_end + 1..]
                .find("</c>")
                .ok_or_else(|| anyhow::anyhow!("unterminated </c> for {a1}"))?;
            tag_end + 1 + close_rel + 4
        };

        let replacement = format!("<c r=\"{a1}\"{style_attr}><f>{escaped_formula}</f></c>");
        let mut out = String::with_capacity(xml.len() + replacement.len());
        out.push_str(&xml[..c_start]);
        out.push_str(&replacement);
        out.push_str(&xml[cell_end..]);
        return Ok(out);
    }

    let new_cell = format!("<c r=\"{a1}\"><f>{escaped_formula}</f></c>");

    // Case 2: row exists (<row r="N"...>...</row>)
    let row_marker = format!("<row r=\"{row}\"");
    if let Some(row_start) = xml.find(&row_marker) {
        let row_tag_end = xml[row_start..]
            .find('>')
            .ok_or_else(|| anyhow::anyhow!("unterminated <row> tag for row {row}"))?
            + row_start;
        if xml[row_start..=row_tag_end].ends_with("/>") {
            // Self-closing row -> expand it
            let open_without_slash = &xml[row_start..row_tag_end - 1];
            let mut out = String::with_capacity(xml.len() + new_cell.len() + 16);
            out.push_str(&xml[..row_start]);
            out.push_str(open_without_slash);
            out.push('>');
            out.push_str(&new_cell);
            out.push_str("</row>");
            out.push_str(&xml[row_tag_end + 1..]);
            return Ok(out);
        }

        let row_close_rel = xml[row_tag_end + 1..]
            .find("</row>")
            .ok_or_else(|| anyhow::anyhow!("unterminated </row> for row {row}"))?;
        let row_close = row_tag_end + 1 + row_close_rel;
        let row_body = &xml[row_tag_end + 1..row_close];

        // Keep cells sorted by column index inside the row (required by strict XLSX parsers)
        let mut insert_offset = row_body.len();
        let mut scan = 0;
        while let Some(rel) = row_body[scan..].find("<c ") {
            let abs = scan + rel;
            if let Some(gt) = row_body[abs..].find('>') {
                let tag = &row_body[abs..=abs + gt];
                if let Some(existing_r) = extract_attr(tag, "r")
                    && let Ok((_, existing_col)) = parse_a1_coords(&existing_r)
                    && existing_col > col
                {
                    insert_offset = abs;
                    break;
                }
                scan = abs + gt + 1;
            } else {
                break;
            }
        }

        let split_at = row_tag_end + 1 + insert_offset;
        let mut out = String::with_capacity(xml.len() + new_cell.len());
        out.push_str(&xml[..split_at]);
        out.push_str(&new_cell);
        out.push_str(&xml[split_at..]);
        return Ok(out);
    }

    // Case 3: insert a new <row r="N"> in sorted row order inside <sheetData>...</sheetData>
    let new_row = format!("<row r=\"{row}\">{new_cell}</row>");
    if let Some(sd_empty) = xml.find("<sheetData/>") {
        let mut out = String::with_capacity(xml.len() + new_row.len() + 32);
        out.push_str(&xml[..sd_empty]);
        out.push_str("<sheetData>");
        out.push_str(&new_row);
        out.push_str("</sheetData>");
        out.push_str(&xml[sd_empty + "<sheetData/>".len()..]);
        return Ok(out);
    }

    let sd_open = xml
        .find("<sheetData>")
        .ok_or_else(|| anyhow::anyhow!("missing <sheetData> in worksheet XML"))?;
    let sd_body_start = sd_open + "<sheetData>".len();
    let sd_close = xml[sd_body_start..]
        .find("</sheetData>")
        .ok_or_else(|| anyhow::anyhow!("missing </sheetData> in worksheet XML"))?
        + sd_body_start;
    let sd_body = &xml[sd_body_start..sd_close];

    let mut insert_offset = sd_body.len();
    let mut scan = 0;
    while let Some(rel) = sd_body[scan..].find("<row ") {
        let abs = scan + rel;
        if let Some(gt) = sd_body[abs..].find('>') {
            let tag = &sd_body[abs..=abs + gt];
            if let Some(existing_r) = extract_attr(tag, "r")
                && let Ok(existing_row) = existing_r.parse::<u32>()
                && existing_row > row
            {
                insert_offset = abs;
                break;
            }
            scan = abs + gt + 1;
        } else {
            break;
        }
    }

    let split_at = sd_body_start + insert_offset;
    let mut out = String::with_capacity(xml.len() + new_row.len());
    out.push_str(&xml[..split_at]);
    out.push_str(&new_row);
    out.push_str(&xml[split_at..]);
    Ok(out)
}

fn extract_attr(tag: &str, name: &str) -> Option<String> {
    let needle = format!(" {name}=\"");
    let start = tag.find(&needle)? + needle.len();
    let end = tag[start..].find('"')? + start;
    Some(tag[start..end].to_string())
}

pub fn compare_zip_parts(before: &[u8], after: &[u8]) -> Result<PreservationReceipt> {
    let before_map = read_all_zip_entries(before)?;
    let after_map = read_all_zip_entries(after)?;

    let mut identical_parts = 0usize;
    let mut modified_parts = Vec::new();
    let mut added_parts = Vec::new();
    let mut removed_parts = Vec::new();

    for (name, b_bytes) in &before_map {
        match after_map.get(name) {
            Some(a_bytes) if a_bytes == b_bytes => identical_parts += 1,
            Some(_) => modified_parts.push(name.clone()),
            None => removed_parts.push(name.clone()),
        }
    }
    for name in after_map.keys() {
        if !before_map.contains_key(name) {
            added_parts.push(name.clone());
        }
    }

    Ok(PreservationReceipt {
        total_parts: after_map.len(),
        identical_parts,
        modified_parts,
        added_parts,
        removed_parts,
    })
}

fn read_all_zip_entries(bytes: &[u8]) -> Result<BTreeMap<String, Vec<u8>>> {
    let mut archive = ZipArchive::new(Cursor::new(bytes))?;
    let mut map = BTreeMap::new();
    for i in 0..archive.len() {
        let mut f = archive.by_index(i)?;
        let name = f.name().to_string();
        let mut data = Vec::new();
        f.read_to_end(&mut data)?;
        map.insert(name, data);
    }
    Ok(map)
}

#[derive(Debug, Clone)]
pub enum FormulaCacheValue {
    Number(f64),
    Bool(bool),
    Text(String),
    Error(String),
}

/// Losslessly inject `<v>` cached values into formula `<c>` cells that currently lack a `<v>`
/// element (e.g., cells evaluated via Sheetforge's `ROW`/`COLUMN` array runtime extensions whose
/// cached values formualizer's conservative publisher left blank).
/// Every other ZIP part and worksheet byte is copied verbatim.
pub fn backfill_formula_caches_lossless(
    xlsx_bytes: &[u8],
    caches: &BTreeMap<(String, u32, u32), FormulaCacheValue>,
) -> Result<(Vec<u8>, usize)> {
    if caches.is_empty() {
        return Ok((xlsx_bytes.to_vec(), 0));
    }

    let mut archive = ZipArchive::new(Cursor::new(xlsx_bytes))?;
    let sheet_targets = map_sheet_names_to_paths(&mut archive)?;

    // Group caches by target worksheet ZIP path
    let mut by_path: BTreeMap<String, BTreeMap<String, &FormulaCacheValue>> = BTreeMap::new();
    for ((sheet, r, c), val) in caches {
        if let Some(target) = sheet_targets.get(sheet) {
            by_path
                .entry(target.clone())
                .or_default()
                .insert(format_a1(*r, *c), val);
        }
    }
    if by_path.is_empty() {
        return Ok((xlsx_bytes.to_vec(), 0));
    }

    let mut total_injected = 0usize;
    let mut out_buf = Vec::with_capacity(xlsx_bytes.len() + 4096);
    {
        let mut writer = ZipWriter::new(Cursor::new(&mut out_buf));
        let opts = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);

        for i in 0..archive.len() {
            let mut file = archive.by_index(i)?;
            let name = file.name().to_string();
            if let Some(cell_map) = by_path.get(&name) {
                let mut xml = String::new();
                file.read_to_string(&mut xml)?;
                let (patched, n) = inject_missing_v_into_sheet_xml(&xml, cell_map);
                total_injected += n;
                writer.start_file(&name, opts)?;
                writer.write_all(patched.as_bytes())?;
            } else {
                writer.raw_copy_file(file)?;
            }
        }
        writer.finish()?;
    }

    Ok((out_buf, total_injected))
}

fn inject_missing_v_into_sheet_xml(
    xml: &str,
    cell_map: &BTreeMap<String, &FormulaCacheValue>,
) -> (String, usize) {
    let mut out = String::with_capacity(xml.len() + cell_map.len() * 24);
    let mut pos = 0usize;
    let mut injected = 0usize;

    while let Some(rel_start) = xml[pos..].find("<c ") {
        let start = pos + rel_start;
        out.push_str(&xml[pos..start]);
        let Some(rel_end) = xml[start..].find("</c>") else {
            out.push_str(&xml[start..]);
            pos = xml.len();
            break;
        };
        let end = start + rel_end + 4;
        let cell_xml = &xml[start..end];

        // Extract r="A1" attribute from opening <c ...> tag
        let open_end = cell_xml.find('>').unwrap_or(cell_xml.len());
        let open_tag = &cell_xml[..open_end];
        let cell_ref = extract_xml_attr(open_tag, "r");

        if let Some(ref a1) = cell_ref
            && let Some(val) = cell_map.get(a1.as_str())
            && cell_xml.contains("<f")
            && !cell_xml.contains("<v>")
            && !cell_xml.contains("<v ")
        {
            let (t_attr, v_inner) = match val {
                FormulaCacheValue::Number(n) => (None, format!("{n}")),
                FormulaCacheValue::Bool(b) => (Some("b"), if *b { "1" } else { "0" }.to_string()),
                FormulaCacheValue::Text(s) => (
                    Some("str"),
                    s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;"),
                ),
                FormulaCacheValue::Error(e) => (
                    Some("e"),
                    e.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;"),
                ),
            };
            // Ensure t="..." attribute on <c ...> matches the cached value type
            let new_open = strip_xml_attr(open_tag, "t");
            let new_open = if let Some(t) = t_attr {
                format!("{new_open} t=\"{t}\"")
            } else {
                new_open
            };
            let body = &cell_xml[open_end + 1..cell_xml.len() - 4];
            out.push_str(&new_open);
            out.push('>');
            out.push_str(body);
            out.push_str("<v>");
            out.push_str(&v_inner);
            out.push_str("</v></c>");
            injected += 1;
        } else {
            out.push_str(cell_xml);
        }
        pos = end;
    }

    if pos < xml.len() {
        out.push_str(&xml[pos..]);
    }
    (out, injected)
}

fn extract_xml_attr(tag: &str, attr: &str) -> Option<String> {
    let needle = format!(" {attr}=\"");
    let start = tag.find(&needle)? + needle.len();
    let end = tag[start..].find('"')? + start;
    Some(tag[start..end].to_string())
}

fn strip_xml_attr(tag: &str, attr: &str) -> String {
    let needle = format!(" {attr}=\"");
    if let Some(start) = tag.find(&needle)
        && let Some(rel_end) = tag[start + needle.len()..].find('"')
    {
        let end = start + needle.len() + rel_end + 1;
        let mut s = String::with_capacity(tag.len());
        s.push_str(&tag[..start]);
        s.push_str(&tag[end..]);
        return s;
    }
    tag.to_string()
}
