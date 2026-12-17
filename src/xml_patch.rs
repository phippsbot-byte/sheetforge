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
    #[serde(skip_serializing)]
    pub sheet_order: Vec<String>,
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
    pub cell_type: Option<String>,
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
    crate::ooxml_sanitize::validate_xlsx_zip_safety(bytes)?;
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

    let mut total_expanded = 0u64;
    inv.sheet_xml_paths = map_sheet_names_to_paths_budgeted(&mut archive, &mut total_expanded)?;
    enrich_workbook_metadata(&mut archive, &mut inv, &mut total_expanded)?;
    Ok(inv)
}

fn enrich_workbook_metadata(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    inv: &mut PackageInventory,
    total_expanded: &mut u64,
) -> Result<()> {
    if archive.by_name("xl/workbook.xml").is_ok() {
        let wb_xml = read_zip_string_budgeted(archive, "xl/workbook.xml", total_expanded)?;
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
                        if let Some(ref n) = sname {
                            inv.sheet_order.push(n.clone());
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
                        if let Some(ref n) = sname {
                            inv.sheet_order.push(n.clone());
                        }
                        if let (Some(n), Some(st)) = (sname, state)
                            && (st == "hidden" || st == "veryHidden")
                        {
                            inv.hidden_sheets.push(format!("{n} ({st})"));
                        }
                    }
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
        let xml = read_zip_string_budgeted(archive, &sp, total_expanded)?;
        inv.data_validations += xml.matches("<dataValidation ").count();
        inv.data_validations += xml.matches("<x14:dataValidation").count();
    }
    Ok(())
}

fn read_zip_string_budgeted(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    path: &str,
    total_expanded: &mut u64,
) -> Result<String> {
    let bytes = crate::ooxml_sanitize::read_zip_entry_bounded_bytes(archive, path, total_expanded)?;
    String::from_utf8(bytes).with_context(|| format!("ZIP part '{path}' is not valid UTF-8"))
}

pub(crate) fn map_sheet_names_to_paths_budgeted(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    total_expanded: &mut u64,
) -> Result<BTreeMap<String, String>> {
    let mut result = BTreeMap::new();
    let has_wb = archive.by_name("xl/workbook.xml").is_ok();
    if !has_wb {
        return Ok(result);
    }
    let wb_xml = read_zip_string_budgeted(archive, "xl/workbook.xml", total_expanded)?;
    let has_rels = archive.by_name("xl/_rels/workbook.xml.rels").is_ok();
    if !has_rels {
        return Ok(result);
    }
    let rels_xml = read_zip_string_budgeted(archive, "xl/_rels/workbook.xml.rels", total_expanded)?;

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
            Err(err) => bail!("malformed xl/_rels/workbook.xml.rels: {err}"),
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
            Err(err) => bail!("malformed xl/workbook.xml: {err}"),
            _ => {}
        }
        buf.clear();
    }

    Ok(result)
}

fn read_zip_entry_to_string_budgeted(
    file: &mut zip::read::ZipFile<'_, Cursor<&[u8]>>,
    name: &str,
    total_expanded: &mut u64,
) -> Result<String> {
    let remaining = crate::ooxml_sanitize::MAX_TOTAL_EXPANDED_BYTES.saturating_sub(*total_expanded);
    let cap = crate::ooxml_sanitize::MAX_ENTRY_EXPANDED_BYTES.min(remaining);
    let mut out = Vec::new();
    file.take(cap.saturating_add(1))
        .read_to_end(&mut out)
        .with_context(|| format!("failed reading ZIP entry '{name}'"))?;
    let actual = out.len() as u64;
    if actual > crate::ooxml_sanitize::MAX_ENTRY_EXPANDED_BYTES {
        bail!(
            "XLSX entry '{name}' actual expanded size exceeds limit ({} bytes)",
            crate::ooxml_sanitize::MAX_ENTRY_EXPANDED_BYTES
        );
    }
    *total_expanded = total_expanded.saturating_add(actual);
    if *total_expanded > crate::ooxml_sanitize::MAX_TOTAL_EXPANDED_BYTES {
        bail!(
            "XLSX cumulative actual expanded size exceeds limit ({} bytes)",
            crate::ooxml_sanitize::MAX_TOTAL_EXPANDED_BYTES
        );
    }
    String::from_utf8(out).with_context(|| format!("non-UTF-8 XML in ZIP entry '{name}'"))
}

pub fn read_shared_strings_budgeted(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    total_expanded: &mut u64,
) -> Result<Vec<String>> {
    if archive.by_name("xl/sharedStrings.xml").is_err() {
        return Ok(Vec::new());
    }
    let xml = read_zip_string_budgeted(archive, "xl/sharedStrings.xml", total_expanded)?;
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
            Err(err) => bail!("malformed xl/sharedStrings.xml: {err}"),
            _ => {}
        }
        buf.clear();
    }
    Ok(strings)
}

pub fn parse_all_sheets_xml_meta(bytes: &[u8]) -> Result<BTreeMap<String, SheetXmlInfo>> {
    crate::ooxml_sanitize::validate_xlsx_zip_safety(bytes)?;
    let mut archive = ZipArchive::new(Cursor::new(bytes))?;
    let mut total_expanded = 0u64;
    let sheet_paths = map_sheet_names_to_paths_budgeted(&mut archive, &mut total_expanded)?;
    let shared_strings = read_shared_strings_budgeted(&mut archive, &mut total_expanded)?;
    let mut out = BTreeMap::new();

    for (sheet_name, path) in sheet_paths {
        let xml = read_zip_string_budgeted(&mut archive, &path, &mut total_expanded)?;
        let info = parse_sheet_xml(&xml, &shared_strings)
            .with_context(|| format!("malformed worksheet XML in '{path}'"))?;
        out.insert(sheet_name, info);
    }
    Ok(out)
}

fn parse_sheet_xml(xml: &str, shared_strings: &[String]) -> Result<SheetXmlInfo> {
    let mut info = SheetXmlInfo::default();
    let mut reader = Reader::from_str(xml);
    let mut buf = Vec::new();

    let mut cur_row_num: u32 = 0;
    let mut cur_col_num: u32 = 0;
    let mut cur_coord: Option<(u32, u32)> = None;
    let mut cur_type: Option<String> = None;
    let mut cur_style: Option<usize> = None;
    let mut cur_formula: Option<String> = None;
    let mut cur_val: Option<String> = None;
    let mut in_f = false;
    let mut in_v = false;
    let mut in_is_t = false;
    let mut open_depth: usize = 0;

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
                } else if name.as_ref() == b"row" {
                    let mut r_idx = None;
                    for attr in e.attributes().flatten() {
                        if attr.key.as_ref() == b"r" {
                            r_idx = attr
                                .unescape_value()
                                .ok()
                                .and_then(|s| s.parse::<u32>().ok());
                        }
                    }
                    cur_row_num = r_idx.unwrap_or_else(|| cur_row_num.saturating_add(1));
                    cur_col_num = 0;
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
                    let resolved_coord = match coord {
                        Some((r, c)) => {
                            cur_col_num = c;
                            (r, c)
                        }
                        None => {
                            cur_col_num = cur_col_num.saturating_add(1);
                            (cur_row_num.max(1), cur_col_num)
                        }
                    };
                    if let Some(s) = style {
                        info.cells.entry(resolved_coord).or_insert(XmlCellMeta {
                            cached_value: None,
                            cell_type: None,
                            style_idx: Some(s),
                        });
                    }
                } else if name.as_ref() == b"f" && cur_coord.is_some() {
                    cur_formula = Some(String::new());
                } else if name.as_ref() == b"v" && cur_coord.is_some() {
                    cur_val = Some(String::new());
                }
            }
            Ok(Event::Start(e)) => {
                open_depth += 1;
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
                        cur_row_num = r_idx.unwrap_or_else(|| cur_row_num.saturating_add(1));
                        cur_col_num = 0;
                        if let Some(h) = ht
                            && h > 0.0
                        {
                            info.row_heights.insert(cur_row_num, h);
                        }
                    }
                    b"c" => {
                        let mut explicit_coord = None;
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
                                        explicit_coord = Some(coords);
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
                        cur_coord = Some(match explicit_coord {
                            Some((r, c)) => {
                                cur_col_num = c;
                                (r, c)
                            }
                            None => {
                                cur_col_num = cur_col_num.saturating_add(1);
                                (cur_row_num.max(1), cur_col_num)
                            }
                        });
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
                open_depth = open_depth.saturating_sub(1);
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
                                    cell_type: cur_type.take(),
                                    style_idx: cur_style.take(),
                                },
                            );
                            let _ = cur_formula.take();
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Eof) => break,
            Err(err) => bail!("XML parse error: {err}"),
            _ => {}
        }
        buf.clear();
    }

    if open_depth != 0 {
        bail!("truncated worksheet XML ({open_depth} unclosed element(s) at EOF)");
    }

    Ok(info)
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

    crate::ooxml_sanitize::validate_xlsx_zip_safety(bytes)?;
    let mut total_expanded = 0u64;
    let mut archive = ZipArchive::new(Cursor::new(bytes))?;
    let sheet_paths = map_sheet_names_to_paths_budgeted(&mut archive, &mut total_expanded)?;
    let mut edits_by_path: BTreeMap<String, Vec<&RawXmlEdit>> = BTreeMap::new();

    for e in edits {
        let Some(path) = sheet_paths.get(&e.sheet) else {
            bail!("sheet '{}' not found in workbook package", e.sheet);
        };
        edits_by_path.entry(path.clone()).or_default().push(e);
    }

    let mut out_buf = Vec::with_capacity(bytes.len() + 4096);
    {
        let mut writer = ZipWriter::new(Cursor::new(&mut out_buf));
        let options =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);

        for i in 0..archive.len() {
            let mut file = archive.by_index(i)?;
            let name = file.name().to_string();

            if let Some(sheet_edits) = edits_by_path.get(&name) {
                let xml = read_zip_entry_to_string_budgeted(&mut file, &name, &mut total_expanded)?;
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
                let xml = read_zip_entry_to_string_budgeted(&mut file, &name, &mut total_expanded)?;
                let updated = set_full_calc_on_load(&xml);
                writer.start_file(&name, options)?;
                writer.write_all(updated.as_bytes())?;
            } else {
                // Keep xl/calcChain.xml intact so untouched legacy formulas never lose their
                // Excel legacy implicit-intersection evidence when unrelated formulas are edited!
                writer.raw_copy_file(file)?;
            }
        }
        writer.finish()?;
    }

    Ok(out_buf)
}

fn set_full_calc_on_load(wb_xml: &str) -> String {
    let mut reader = Reader::from_str(wb_xml);
    let mut calc_pr_match: Option<(usize, usize, String, bool, Vec<(String, String)>)> = None;
    let mut wb_close_start: Option<(usize, String)> = None;

    loop {
        let pos_before = reader.buffer_position() as usize;
        match reader.read_event() {
            Ok(Event::Empty(ref e)) => {
                let pos_after = reader.buffer_position() as usize;
                let tag_start = event_tag_start_xml(wb_xml, pos_before);
                if e.local_name().as_ref() == b"calcPr" {
                    let qname = String::from_utf8_lossy(e.name().as_ref()).into_owned();
                    let mut attrs = Vec::new();
                    for attr in e.attributes().flatten() {
                        if let Ok(v) = attr.unescape_value() {
                            let k = String::from_utf8_lossy(attr.key.as_ref()).into_owned();
                            attrs.push((k, v.into_owned()));
                        }
                    }
                    calc_pr_match = Some((tag_start, pos_after, qname, true, attrs));
                    break;
                }
            }
            Ok(Event::Start(ref e)) => {
                let pos_after = reader.buffer_position() as usize;
                let tag_start = event_tag_start_xml(wb_xml, pos_before);
                if e.local_name().as_ref() == b"calcPr" {
                    let qname = String::from_utf8_lossy(e.name().as_ref()).into_owned();
                    let mut attrs = Vec::new();
                    for attr in e.attributes().flatten() {
                        if let Ok(v) = attr.unescape_value() {
                            let k = String::from_utf8_lossy(attr.key.as_ref()).into_owned();
                            attrs.push((k, v.into_owned()));
                        }
                    }
                    calc_pr_match = Some((tag_start, pos_after, qname, false, attrs));
                    break;
                }
            }
            Ok(Event::End(ref e)) => {
                if e.local_name().as_ref() == b"workbook" {
                    let end_start = event_tag_start_xml(wb_xml, pos_before);
                    let qname = String::from_utf8_lossy(e.name().as_ref()).into_owned();
                    let pfx = qname
                        .split_once(':')
                        .map(|(p, _)| format!("{p}:"))
                        .unwrap_or_default();
                    wb_close_start = Some((end_start, pfx));
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    if let Some((start, end, qname, is_empty, mut attrs)) = calc_pr_match {
        let mut found = false;
        for (k, v) in &mut attrs {
            if k == "fullCalcOnLoad" {
                *v = "1".to_string();
                found = true;
            }
        }
        if !found {
            attrs.push(("fullCalcOnLoad".to_string(), "1".to_string()));
        }
        let mut new_tag = format!("<{qname}");
        for (k, v) in &attrs {
            new_tag.push_str(&format!(" {k}=\"{}\"", xml_escape(v)));
        }
        if is_empty {
            new_tag.push_str("/>");
        } else {
            new_tag.push('>');
        }
        let mut out = String::with_capacity(wb_xml.len() + 24);
        out.push_str(&wb_xml[..start]);
        out.push_str(&new_tag);
        out.push_str(&wb_xml[end..]);
        out
    } else if let Some((close, pfx)) = wb_close_start {
        let mut out = String::with_capacity(wb_xml.len() + 48);
        out.push_str(&wb_xml[..close]);
        out.push_str(&format!("<{pfx}calcPr calcId=\"191029\" fullCalcOnLoad=\"1\"/>"));
        out.push_str(&wb_xml[close..]);
        out
    } else {
        wb_xml.to_string()
    }
}

fn format_raw_cell_xml_with_prefix(
    a1: &str,
    pfx: &str,
    preserved_attrs: &str,
    val: &RawXmlValue,
) -> String {
    match val {
        RawXmlValue::Number(n) => {
            let ns = if n.fract() == 0.0 && n.abs() < 1e15 {
                format!("{:.0}", n)
            } else {
                format!("{n}")
            };
            format!("<{pfx}c r=\"{a1}\"{preserved_attrs}><{pfx}v>{ns}</{pfx}v></{pfx}c>")
        }
        RawXmlValue::Text(s) => {
            let esc = xml_escape(s);
            format!(
                "<{pfx}c r=\"{a1}\"{preserved_attrs} t=\"inlineStr\"><{pfx}is><{pfx}t>{esc}</{pfx}t></{pfx}is></{pfx}c>"
            )
        }
        RawXmlValue::Bool(b) => {
            let bv = if *b { "1" } else { "0" };
            format!("<{pfx}c r=\"{a1}\"{preserved_attrs} t=\"b\"><{pfx}v>{bv}</{pfx}v></{pfx}c>")
        }
        RawXmlValue::Formula(f) => {
            let clean = f.strip_prefix('=').unwrap_or(f);
            let esc = xml_escape(clean);
            format!("<{pfx}c r=\"{a1}\"{preserved_attrs}><{pfx}f>{esc}</{pfx}f></{pfx}c>")
        }
        RawXmlValue::Clear => {
            // Always keep an explicit empty `<c r="A1"/>` so implicit-coordinate followers NEVER shift left!
            format!("<{pfx}c r=\"{a1}\"{preserved_attrs}/>")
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
    upsert_cell_span_based(xml, row, col, a1, val)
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

fn event_tag_start_xml(xml: &str, pos_before: usize) -> usize {
    if xml.as_bytes().get(pos_before) == Some(&b'<') {
        pos_before
    } else {
        xml[..pos_before.min(xml.len())]
            .rfind('<')
            .unwrap_or(pos_before)
    }
}

fn collect_preserved_cell_attrs(e: &quick_xml::events::BytesStart<'_>) -> String {
    let mut out = String::new();
    for attr in e.attributes().flatten() {
        let k = attr.key.as_ref();
        if k == b"s" || k == b"xmlns" || k.starts_with(b"xmlns:") {
            if let Ok(v) = attr.unescape_value() {
                let k_str = String::from_utf8_lossy(k);
                let v_esc = xml_escape(&v);
                out.push_str(&format!(" {k_str}=\"{v_esc}\""));
            }
        }
    }
    out
}

/// Unified `quick-xml` span-based cell upserter shared by BOTH normal formula injection AND
/// `--no-recalc` surgical patching!
/// Handles arbitrary attribute order (`<row ht="12" r="1">`), multiline tags (`<row\n r="1">`),
/// single-quoted `r='A1'`, namespace prefixes (`<x:row>`), cell-local `xmlns:*` declarations,
/// implicit coordinates, duplicate rows (always targeting the LAST/winning row), and truncated XML.
fn upsert_cell_span_based(
    xml: &str,
    row: u32,
    col: u32,
    a1: &str,
    val: &RawXmlValue,
) -> Result<String> {
    let mut reader = Reader::from_str(xml);

    let mut cur_row_num: u32 = 0;
    let mut cur_col_num: u32 = 0;
    let mut in_target_row = false;
    let mut target_row_open_end: Option<usize> = None;
    let mut target_row_start: Option<usize> = None;
    let mut target_row_is_empty = false;
    let mut target_row_close_start: Option<usize> = None;
    let mut target_row_prefix = String::new();
    let mut cell_insert_pos: Option<usize> = None;

    let mut cur_cell_start: Option<usize> = None;
    let mut cur_cell_coord: Option<(u32, u32)> = None;
    let mut cur_cell_preserved_attrs = String::new();
    let mut cur_cell_prefix = String::new();
    let mut cur_cell_shared_anchor_si: Option<u32> = None;
    let mut matched_cell: Option<(usize, usize, String, String, Option<u32>)> = None;
    let mut shared_si_counts: HashMap<u32, usize> = HashMap::new();

    let mut sd_open_end: Option<usize> = None;
    let mut sd_empty_span: Option<(usize, usize, String)> = None;
    let mut sd_close_start: Option<usize> = None;
    let mut row_insert_pos: Option<usize> = None;
    let mut sheet_prefix = String::new();

    loop {
        let pos_before = reader.buffer_position() as usize;
        match reader.read_event() {
            Ok(Event::Start(ref e)) => {
                let pos_after = reader.buffer_position() as usize;
                let tag_start = event_tag_start_xml(xml, pos_before);
                let qname = String::from_utf8_lossy(e.name().as_ref()).into_owned();
                let prefix = qname
                    .split_once(':')
                    .map(|(p, _)| format!("{p}:"))
                    .unwrap_or_default();
                let local = e.local_name();
                match local.as_ref() {
                    b"sheetData" => {
                        sd_open_end = Some(pos_after);
                        sheet_prefix = prefix;
                    }
                    b"row" => {
                        let mut r_idx = None;
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == b"r" {
                                r_idx = attr
                                    .unescape_value()
                                    .ok()
                                    .and_then(|s| s.parse::<u32>().ok());
                            }
                        }
                        cur_row_num = r_idx.unwrap_or_else(|| cur_row_num.saturating_add(1));
                        cur_col_num = 0;
                        if cur_row_num == row {
                            // Always target the LAST (winning) row on duplicate rows!
                            in_target_row = true;
                            target_row_start = Some(tag_start);
                            target_row_open_end = Some(pos_after);
                            target_row_is_empty = false;
                            target_row_close_start = None;
                            target_row_prefix = prefix;
                            cell_insert_pos = None;
                            matched_cell = None;
                        } else if cur_row_num > row && row_insert_pos.is_none() {
                            row_insert_pos = Some(tag_start);
                        }
                    }
                    b"c" => {
                        let mut explicit_coord = None;
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == b"r"
                                && let Ok(v) = attr.unescape_value()
                                && let Ok(coords) = parse_a1_coords(&v)
                            {
                                explicit_coord = Some(coords);
                            }
                        }
                        let (cr, cc) = match explicit_coord {
                            Some((r, c)) => {
                                cur_col_num = c;
                                (r, c)
                            }
                            None => {
                                cur_col_num = cur_col_num.saturating_add(1);
                                (cur_row_num.max(1), cur_col_num)
                            }
                        };
                        if in_target_row && cc > col && cell_insert_pos.is_none() {
                            cell_insert_pos = Some(tag_start);
                        }
                        cur_cell_start = Some(tag_start);
                        cur_cell_coord = Some((cr, cc));
                        cur_cell_preserved_attrs = collect_preserved_cell_attrs(e);
                        cur_cell_prefix = prefix;
                        cur_cell_shared_anchor_si = None;
                    }
                    b"f" if cur_cell_start.is_some() => {
                        let mut is_shared = false;
                        let mut has_ref = false;
                        let mut si_val = None;
                        for attr in e.attributes().flatten() {
                            match attr.key.as_ref() {
                                b"t" => is_shared = attr.unescape_value().ok().as_deref() == Some("shared"),
                                b"ref" => has_ref = true,
                                b"si" => si_val = attr.unescape_value().ok().and_then(|s| s.trim().parse::<u32>().ok()),
                                _ => {}
                            }
                        }
                        if is_shared && let Some(si) = si_val {
                            *shared_si_counts.entry(si).or_insert(0) += 1;
                            if has_ref {
                                cur_cell_shared_anchor_si = Some(si);
                            }
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Empty(ref e)) => {
                let pos_after = reader.buffer_position() as usize;
                let tag_start = event_tag_start_xml(xml, pos_before);
                let qname = String::from_utf8_lossy(e.name().as_ref()).into_owned();
                let prefix = qname
                    .split_once(':')
                    .map(|(p, _)| format!("{p}:"))
                    .unwrap_or_default();
                let local = e.local_name();
                match local.as_ref() {
                    b"sheetData" => {
                        sd_empty_span = Some((tag_start, pos_after, prefix));
                    }
                    b"row" => {
                        let mut r_idx = None;
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == b"r" {
                                r_idx = attr
                                    .unescape_value()
                                    .ok()
                                    .and_then(|s| s.parse::<u32>().ok());
                            }
                        }
                        cur_row_num = r_idx.unwrap_or_else(|| cur_row_num.saturating_add(1));
                        cur_col_num = 0;
                        if cur_row_num == row {
                            target_row_start = Some(tag_start);
                            target_row_open_end = Some(pos_after);
                            target_row_is_empty = true;
                            target_row_prefix = prefix;
                            cell_insert_pos = None;
                            matched_cell = None;
                        } else if cur_row_num > row && row_insert_pos.is_none() {
                            row_insert_pos = Some(tag_start);
                        }
                    }
                    b"c" => {
                        let mut explicit_coord = None;
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == b"r"
                                && let Ok(v) = attr.unescape_value()
                                && let Ok(coords) = parse_a1_coords(&v)
                            {
                                explicit_coord = Some(coords);
                            }
                        }
                        let (cr, cc) = match explicit_coord {
                            Some((r, c)) => {
                                cur_col_num = c;
                                (r, c)
                            }
                            None => {
                                cur_col_num = cur_col_num.saturating_add(1);
                                (cur_row_num.max(1), cur_col_num)
                            }
                        };
                        if (cr, cc) == (row, col) && in_target_row {
                            matched_cell = Some((
                                tag_start,
                                pos_after,
                                collect_preserved_cell_attrs(e),
                                prefix,
                                None,
                            ));
                        } else if in_target_row && cc > col && cell_insert_pos.is_none() {
                            cell_insert_pos = Some(tag_start);
                        }
                    }
                    b"f" if cur_cell_start.is_some() => {
                        let mut is_shared = false;
                        let mut has_ref = false;
                        let mut si_val = None;
                        for attr in e.attributes().flatten() {
                            match attr.key.as_ref() {
                                b"t" => is_shared = attr.unescape_value().ok().as_deref() == Some("shared"),
                                b"ref" => has_ref = true,
                                b"si" => si_val = attr.unescape_value().ok().and_then(|s| s.trim().parse::<u32>().ok()),
                                _ => {}
                            }
                        }
                        if is_shared && let Some(si) = si_val {
                            *shared_si_counts.entry(si).or_insert(0) += 1;
                            if has_ref {
                                cur_cell_shared_anchor_si = Some(si);
                            }
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::End(ref e)) => {
                let pos_after = reader.buffer_position() as usize;
                let end_start = event_tag_start_xml(xml, pos_before);
                match e.local_name().as_ref() {
                    b"c" => {
                        if let (Some(cs), Some(coord)) = (cur_cell_start.take(), cur_cell_coord.take()) {
                            if coord == (row, col) && in_target_row {
                                matched_cell = Some((
                                    cs,
                                    pos_after,
                                    std::mem::take(&mut cur_cell_preserved_attrs),
                                    cur_cell_prefix.clone(),
                                    cur_cell_shared_anchor_si.take(),
                                ));
                            }
                        }
                        cur_cell_preserved_attrs.clear();
                        cur_cell_shared_anchor_si = None;
                    }
                    b"row" => {
                        if in_target_row {
                            target_row_close_start = Some(end_start);
                            in_target_row = false;
                        }
                    }
                    b"sheetData" => {
                        sd_close_start = Some(end_start);
                    }
                    _ => {}
                }
            }
            Ok(Event::Eof) => break,
            Err(err) => bail!("malformed worksheet XML while patching cell {a1}: {err}"),
            _ => {}
        }
    }

    if sd_open_end.is_some() && sd_close_start.is_none() {
        bail!("truncated <sheetData> (missing closing </sheetData>) while patching cell {a1}");
    }
    if target_row_start.is_some() && !target_row_is_empty && target_row_close_start.is_none() {
        bail!("truncated <row r=\"{row}\"> (missing closing </row>) while patching cell {a1}");
    }

    // Case 1: existing cell at (row, col) in winning row -> replace in place (preserving style, xmlns:*, prefix!)
    if let Some((cs, ce, preserved_attrs, pfx, shared_anchor_si)) = matched_cell {
        if let Some(si) = shared_anchor_si {
            let family_size = shared_si_counts.get(&si).copied().unwrap_or(0);
            if family_size > 1 {
                bail!(
                    "refusing to overwrite shared-formula anchor {a1} (si={si}) while {} shared follower cell(s) depend on it; overwriting it directly in XML would orphan followers",
                    family_size - 1
                );
            }
        }
        let replacement = format_raw_cell_xml_with_prefix(a1, &pfx, &preserved_attrs, val);
        let mut out = String::with_capacity(xml.len() + replacement.len());
        out.push_str(&xml[..cs]);
        out.push_str(&replacement);
        out.push_str(&xml[ce..]);
        return Ok(out);
    }

    if matches!(val, RawXmlValue::Clear) {
        return Ok(xml.to_string());
    }

    // Case 2: winning row exists -> insert new cell into existing row in column order
    if let (Some(rs), Some(roe)) = (target_row_start, target_row_open_end) {
        let pfx = &target_row_prefix;
        let new_cell = format_raw_cell_xml_with_prefix(a1, pfx, "", val);
        if target_row_is_empty {
            let open_tag = &xml[rs..roe];
            let open_without_slash = open_tag
                .strip_suffix("/>")
                .unwrap_or(open_tag.trim_end_matches('>'));
            let mut out = String::with_capacity(xml.len() + new_cell.len() + 16);
            out.push_str(&xml[..rs]);
            out.push_str(open_without_slash);
            out.push('>');
            out.push_str(&new_cell);
            out.push_str(&format!("</{pfx}row>"));
            out.push_str(&xml[roe..]);
            return Ok(out);
        }
        let split_at = cell_insert_pos
            .or(target_row_close_start)
            .ok_or_else(|| anyhow::anyhow!("unterminated </row> for row {row}"))?;
        let mut out = String::with_capacity(xml.len() + new_cell.len());
        out.push_str(&xml[..split_at]);
        out.push_str(&new_cell);
        out.push_str(&xml[split_at..]);
        return Ok(out);
    }

    // Case 3: insert a new <row r="N"> in sorted row order inside <sheetData>
    if let Some((es, ee, pfx)) = sd_empty_span {
        let open_tag = &xml[es..ee];
        let open_without_slash = open_tag
            .strip_suffix("/>")
            .unwrap_or(open_tag.trim_end_matches('>'));
        let new_cell = format_raw_cell_xml_with_prefix(a1, &pfx, "", val);
        let new_row = format!("<{pfx}row r=\"{row}\">{new_cell}</{pfx}row>");
        let mut out = String::with_capacity(xml.len() + new_row.len() + 32);
        out.push_str(&xml[..es]);
        out.push_str(open_without_slash);
        out.push('>');
        out.push_str(&new_row);
        out.push_str(&format!("</{pfx}sheetData>"));
        out.push_str(&xml[ee..]);
        return Ok(out);
    }

    let _ = sd_open_end.ok_or_else(|| anyhow::anyhow!("missing <sheetData> in worksheet XML"))?;
    let sd_close =
        sd_close_start.ok_or_else(|| anyhow::anyhow!("missing </sheetData> in worksheet XML"))?;
    let pfx = &sheet_prefix;
    let new_cell = format_raw_cell_xml_with_prefix(a1, pfx, "", val);
    let new_row = format!("<{pfx}row r=\"{row}\">{new_cell}</{pfx}row>");
    let split_at = row_insert_pos.unwrap_or(sd_close);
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
    crate::ooxml_sanitize::validate_xlsx_zip_safety(bytes)?;
    let mut archive = ZipArchive::new(Cursor::new(bytes))?;
    let mut names = Vec::with_capacity(archive.len());
    for i in 0..archive.len() {
        names.push(archive.by_index(i)?.name().to_string());
    }
    let mut total_expanded = 0u64;
    let mut map = BTreeMap::new();
    for name in names {
        let data = crate::ooxml_sanitize::read_zip_entry_bounded_bytes(
            &mut archive,
            &name,
            &mut total_expanded,
        )?;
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

    crate::ooxml_sanitize::validate_xlsx_zip_safety(xlsx_bytes)?;
    let mut total_expanded = 0u64;
    let mut archive = ZipArchive::new(Cursor::new(xlsx_bytes))?;
    let sheet_targets = map_sheet_names_to_paths_budgeted(&mut archive, &mut total_expanded)?;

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
                let xml = read_zip_entry_to_string_budgeted(&mut file, &name, &mut total_expanded)?;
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

/// M4 fix: `quick-xml` span-based missing-`<v>` backfill handling multiline `<c\nr="B1">`,
/// single-quoted `r='B1'`, whitespace around `=`, namespace prefixes, self-closing `<c/>`,
/// empty `<v/>`/`<v></v>`, and implicit cell coordinates.
fn inject_missing_v_into_sheet_xml(
    xml: &str,
    cell_map: &BTreeMap<String, &FormulaCacheValue>,
) -> (String, usize) {
    let mut reader = Reader::from_str(xml);
    let mut patches: Vec<(usize, usize, String)> = Vec::new();
    let mut injected = 0usize;

    let mut cur_row_num: u32 = 0;
    let mut cur_col_num: u32 = 0;
    let mut cur_cell_start: Option<usize> = None;
    let mut cur_cell_open_end: Option<usize> = None;
    let mut cur_cell_a1: Option<String> = None;
    let mut cur_cell_prefix = String::new();
    let mut cur_has_f = false;
    let mut cur_v_span: Option<(usize, usize)> = None;
    let mut cur_v_start: Option<usize> = None;
    let mut cur_v_nonempty = false;
    let mut in_v = false;

    loop {
        let pos_before = reader.buffer_position() as usize;
        match reader.read_event() {
            Ok(Event::Start(ref e)) => {
                let pos_after = reader.buffer_position() as usize;
                let tag_start = event_tag_start_xml(xml, pos_before);
                let qname = String::from_utf8_lossy(e.name().as_ref()).into_owned();
                let prefix = qname
                    .split_once(':')
                    .map(|(p, _)| format!("{p}:"))
                    .unwrap_or_default();
                match e.local_name().as_ref() {
                    b"row" => {
                        let mut r_idx = None;
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == b"r" {
                                r_idx = attr
                                    .unescape_value()
                                    .ok()
                                    .and_then(|s| s.parse::<u32>().ok());
                            }
                        }
                        cur_row_num = r_idx.unwrap_or_else(|| cur_row_num.saturating_add(1));
                        cur_col_num = 0;
                    }
                    b"c" => {
                        let mut explicit_a1 = None;
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == b"r"
                                && let Ok(v) = attr.unescape_value()
                            {
                                explicit_a1 = Some(v.into_owned());
                            }
                        }
                        let a1 = match explicit_a1 {
                            Some(s) => {
                                if let Ok((_, c)) = parse_a1_coords(&s) {
                                    cur_col_num = c;
                                }
                                s
                            }
                            None => {
                                cur_col_num = cur_col_num.saturating_add(1);
                                format_a1(cur_row_num.max(1), cur_col_num)
                            }
                        };
                        cur_cell_start = Some(tag_start);
                        cur_cell_open_end = Some(pos_after);
                        cur_cell_a1 = Some(a1);
                        cur_cell_prefix = prefix;
                        cur_has_f = false;
                        cur_v_span = None;
                        cur_v_start = None;
                        cur_v_nonempty = false;
                        in_v = false;
                    }
                    b"f" if cur_cell_start.is_some() => {
                        cur_has_f = true;
                    }
                    b"v" if cur_cell_start.is_some() => {
                        cur_v_start = Some(tag_start);
                        in_v = true;
                    }
                    _ => {}
                }
            }
            Ok(Event::Empty(ref e)) => {
                let pos_after = reader.buffer_position() as usize;
                let tag_start = event_tag_start_xml(xml, pos_before);
                match e.local_name().as_ref() {
                    b"row" => {
                        let mut r_idx = None;
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == b"r" {
                                r_idx = attr
                                    .unescape_value()
                                    .ok()
                                    .and_then(|s| s.parse::<u32>().ok());
                            }
                        }
                        cur_row_num = r_idx.unwrap_or_else(|| cur_row_num.saturating_add(1));
                        cur_col_num = 0;
                    }
                    b"c" => {
                        let mut explicit_col = None;
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == b"r"
                                && let Ok(v) = attr.unescape_value()
                                && let Ok((_, c)) = parse_a1_coords(&v)
                            {
                                explicit_col = Some(c);
                            }
                        }
                        cur_col_num = explicit_col.unwrap_or_else(|| cur_col_num.saturating_add(1));
                    }
                    b"f" if cur_cell_start.is_some() => {
                        cur_has_f = true;
                    }
                    b"v" if cur_cell_start.is_some() => {
                        cur_v_span = Some((tag_start, pos_after));
                    }
                    _ => {}
                }
            }
            Ok(Event::Text(ref e)) => {
                if in_v && let Ok(t) = e.unescape() && !t.trim().is_empty() {
                    cur_v_nonempty = true;
                }
            }
            Ok(Event::End(ref e)) => {
                let pos_after = reader.buffer_position() as usize;
                let end_start = event_tag_start_xml(xml, pos_before);
                match e.local_name().as_ref() {
                    b"v" => {
                        if let Some(vs) = cur_v_start.take() {
                            cur_v_span = Some((vs, pos_after));
                        }
                        in_v = false;
                    }
                    b"c" => {
                        if let (Some(cs), Some(coe), Some(a1)) = (
                            cur_cell_start.take(),
                            cur_cell_open_end.take(),
                            cur_cell_a1.take(),
                        ) {
                            if cur_has_f
                                && !cur_v_nonempty
                                && let Some(val) = cell_map.get(a1.as_str())
                            {
                                let (t_attr, v_inner) = match val {
                                    FormulaCacheValue::Number(n) => (None, format!("{n}")),
                                    FormulaCacheValue::Bool(b) => {
                                        (Some("b"), if *b { "1" } else { "0" }.to_string())
                                    }
                                    FormulaCacheValue::Text(s) => (
                                        Some("str"),
                                        s.replace('&', "&amp;")
                                            .replace('<', "&lt;")
                                            .replace('>', "&gt;"),
                                    ),
                                    FormulaCacheValue::Error(e) => (
                                        Some("e"),
                                        e.replace('&', "&amp;")
                                            .replace('<', "&lt;")
                                            .replace('>', "&gt;"),
                                    ),
                                };
                                let pfx = &cur_cell_prefix;
                                let open_tag = &xml[cs..coe - 1];
                                let stripped_open =
                                    crate::ooxml_sanitize::strip_xml_attr_span_aware(open_tag, "t");
                                let new_open = if let Some(t) = t_attr {
                                    format!("{stripped_open} t=\"{t}\">")
                                } else {
                                    format!("{stripped_open}>")
                                };
                                let body = &xml[coe..end_start];
                                let mut replacement = String::with_capacity(body.len() + 64);
                                replacement.push_str(&new_open);
                                if let Some((vs, ve)) = cur_v_span {
                                    let rel_vs = vs - coe;
                                    let rel_ve = ve - coe;
                                    replacement.push_str(&body[..rel_vs]);
                                    replacement.push_str(&format!("<{pfx}v>{v_inner}</{pfx}v>"));
                                    replacement.push_str(&body[rel_ve..]);
                                } else {
                                    replacement.push_str(body);
                                    replacement.push_str(&format!("<{pfx}v>{v_inner}</{pfx}v>"));
                                }
                                replacement.push_str(&xml[end_start..pos_after]);
                                patches.push((cs, pos_after, replacement));
                                injected += 1;
                            }
                        }
                        cur_has_f = false;
                        cur_v_span = None;
                        cur_v_nonempty = false;
                        in_v = false;
                    }
                    _ => {}
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }

    if patches.is_empty() {
        return (xml.to_string(), 0);
    }
    let mut out = String::with_capacity(xml.len() + patches.len() * 32);
    let mut cursor = 0usize;
    for (s, e, rep) in patches {
        if s >= cursor && e <= xml.len() {
            out.push_str(&xml[cursor..s]);
            out.push_str(&rep);
            cursor = e;
        }
    }
    out.push_str(&xml[cursor..]);
    (out, injected)
}
