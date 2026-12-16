use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::path::Path;
use std::time::Instant;

use anyhow::{Context, Result, bail};
use calamine::{Data, Reader, open_workbook_auto};
use serde::Serialize;

use crate::address::{format_a1, letters_to_col, parse_cell_ref};
use crate::format::StyleRegistry;
use crate::xml_patch::parse_all_sheets_xml_meta;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TraceDirection {
    Precedents,
    Dependents,
    Both,
}

impl TraceDirection {
    pub fn parse(s: &str) -> Result<Self> {
        match s.trim().to_ascii_lowercase().as_str() {
            "precedents" | "up" | "inputs" => Ok(Self::Precedents),
            "dependents" | "down" | "outputs" => Ok(Self::Dependents),
            "both" | "all" => Ok(Self::Both),
            other => bail!("unknown trace direction '{other}' (expected precedents, dependents, or both)"),
        }
    }
}

#[derive(Debug, Clone, Serialize)]
pub struct TraceNode {
    pub address: String,
    pub sheet: String,
    pub cell: String,
    pub value: String,
    pub formula: Option<String>,
    pub is_input: bool,
    pub cycle: bool,
    pub children: Vec<TraceNode>,
}

#[derive(Debug, Clone, Serialize)]
pub struct RootInput {
    pub address: String,
    pub value: String,
    pub label_hint: Option<String>,
}

#[derive(Debug, Clone, Serialize)]
pub struct TraceReport {
    pub path: String,
    pub target: String,
    pub value: String,
    pub formula: Option<String>,
    pub depth: usize,
    pub elapsed_ms: f64,
    pub precedents: Option<TraceNode>,
    pub dependents: Option<TraceNode>,
    pub root_inputs: Vec<RootInput>,
    pub total_precedents: usize,
    pub total_dependents: usize,
}

#[derive(Debug, Clone)]
enum RefSpan {
    Cell(String, u32, u32),
    Range(String, u32, u32, u32, u32),
}

/// Extract all cell and range references from an Excel formula string.
/// Handles same-sheet (`B2`, `$B$2:E5`) and cross-sheet (`Assumptions!$B$2`, `'Income Statement'!B5:F5`).
#[allow(dead_code)]
pub fn extract_formula_refs(formula: &str, default_sheet: &str) -> Vec<(String, u32, u32)> {
    let spans = extract_formula_spans(formula, default_sheet);
    let mut out = Vec::new();
    let mut seen = BTreeSet::new();
    for sp in spans {
        match sp {
            RefSpan::Cell(s, r, c) => {
                if seen.insert((s.clone(), r, c)) {
                    out.push((s, r, c));
                }
            }
            RefSpan::Range(s, r1, c1, r2, c2) => {
                // Cap range expansion at 500 cells per single ref to keep huge SUM(A1:A100000) instant
                let rows = (r2 - r1 + 1) as usize;
                let cols = (c2 - c1 + 1) as usize;
                if rows.saturating_mul(cols) <= 500 {
                    for r in r1..=r2 {
                        for c in c1..=c2 {
                            if seen.insert((s.clone(), r, c)) {
                                out.push((s.clone(), r, c));
                            }
                        }
                    }
                } else {
                    // Record endpoints for massive ranges so graph stays fast & informative
                    for &(r, c) in &[(r1, c1), (r2, c2)] {
                        if seen.insert((s.clone(), r, c)) {
                            out.push((s.clone(), r, c));
                        }
                    }
                }
            }
        }
    }
    out
}

fn extract_formula_spans(formula: &str, default_sheet: &str) -> Vec<RefSpan> {
    let bytes = formula.as_bytes();
    let n = bytes.len();
    let mut i = 0usize;
    let mut in_str = false;
    let mut spans = Vec::new();

    while i < n {
        let b = bytes[i];
        if b == b'"' {
            in_str = !in_str;
            i += 1;
            continue;
        }
        if in_str {
            i += 1;
            continue;
        }

        // Case 1: Quoted sheet prefix 'My Sheet'!A1(:B2)
        if b == b'\'' {
            let mut j = i + 1;
            let mut sheet_name = String::new();
            while j < n {
                if bytes[j] == b'\'' {
                    if j + 1 < n && bytes[j + 1] == b'\'' {
                        sheet_name.push('\'');
                        j += 2;
                        continue;
                    }
                    break;
                }
                sheet_name.push(bytes[j] as char);
                j += 1;
            }
            if j + 1 < n && bytes[j] == b'\'' && bytes[j + 1] == b'!' {
                let ref_start = j + 2;
                if let Some((span, next_i)) = parse_a1_or_range_at(formula, ref_start, &sheet_name) {
                    spans.push(span);
                    i = next_i;
                    continue;
                }
            }
            i += 1;
            continue;
        }

        // Case 2: Unquoted sheet prefix SheetName!A1(:B2) OR direct cell ref A1(:B2)
        let prev_ok = i == 0 || !is_ident_char(bytes[i - 1]);
        if prev_ok && (b.is_ascii_alphabetic() || b == b'$' || b == b'_') {
            // Check if followed by '!' as an unquoted sheet name
            let mut k = i;
            while k < n && (bytes[k].is_ascii_alphanumeric() || bytes[k] == b'_' || bytes[k] == b'.') {
                k += 1;
            }
            if k > i && k < n && bytes[k] == b'!' {
                let sheet_name = &formula[i..k];
                if let Some((span, next_i)) = parse_a1_or_range_at(formula, k + 1, sheet_name) {
                    spans.push(span);
                    i = next_i;
                    continue;
                }
            }
            // Otherwise try direct cell/range on default_sheet
            if let Some((span, next_i)) = parse_a1_or_range_at(formula, i, default_sheet) {
                // Make sure this isn't a function name like SUM( or LOG10(
                let after = next_i;
                let followed_by_paren = after < n && bytes[after] == b'(';
                if !followed_by_paren {
                    spans.push(span);
                    i = next_i;
                    continue;
                }
            }
        }

        i += 1;
    }

    spans
}

fn is_ident_char(b: u8) -> bool {
    b.is_ascii_alphanumeric() || b == b'_' || b == b'.'
}

fn parse_single_coord_at(s: &str, start: usize) -> Option<(u32, u32, usize)> {
    let bytes = s.as_bytes();
    let n = bytes.len();
    let mut i = start;
    if i < n && bytes[i] == b'$' {
        i += 1;
    }
    let col_start = i;
    while i < n && bytes[i].is_ascii_alphabetic() {
        i += 1;
    }
    let col_len = i - col_start;
    if col_len == 0 || col_len > 3 {
        return None;
    }
    let col_str = &s[col_start..i];
    if i < n && bytes[i] == b'$' {
        i += 1;
    }
    let row_start = i;
    while i < n && bytes[i].is_ascii_digit() {
        i += 1;
    }
    if i == row_start {
        return None;
    }
    // Reject if immediately followed by alphanumeric (e.g. A1B)
    if i < n && (bytes[i].is_ascii_alphanumeric() || bytes[i] == b'_') {
        return None;
    }
    let col = letters_to_col(col_str).ok()?;
    let row: u32 = s[row_start..i].parse().ok()?;
    if row == 0 || row > 1_048_576 || col == 0 || col > 16_384 {
        return None;
    }
    Some((row, col, i))
}

fn parse_a1_or_range_at(s: &str, start: usize, sheet: &str) -> Option<(RefSpan, usize)> {
    let (r1, c1, mut end) = parse_single_coord_at(s, start)?;
    let bytes = s.as_bytes();
    if end < bytes.len() && bytes[end] == b':' {
        if let Some((r2, c2, end2)) = parse_single_coord_at(s, end + 1) {
            end = end2;
            return Some((
                RefSpan::Range(sheet.to_string(), r1.min(r2), c1.min(c2), r1.max(r2), c1.max(c2)),
                end,
            ));
        }
    }
    Some((RefSpan::Cell(sheet.to_string(), r1, c1), end))
}

fn format_cell_addr(sheet: &str, r: u32, c: u32) -> String {
    let a1 = format_a1(r, c);
    if sheet.contains(' ') || sheet.contains('-') || sheet.contains('\'') {
        format!("'{}'!{a1}", sheet.replace('\'', "''"))
    } else {
        format!("{sheet}!{a1}")
    }
}

pub fn trace_cell(
    path: &Path,
    cell_spec: &str,
    direction: TraceDirection,
    max_depth: usize,
) -> Result<TraceReport> {
    let t0 = Instant::now();
    let depth = max_depth.clamp(1, 12);

    let mut wb = open_workbook_auto(path)
        .with_context(|| format!("failed to open '{}'", path.display()))?;
    let sheet_names = wb.sheet_names().to_vec();
    if sheet_names.is_empty() {
        bail!("workbook has no sheets");
    }

    let cref = parse_cell_ref(cell_spec)?;
    let target_sheet = cref.sheet.unwrap_or_else(|| sheet_names[0].clone());
    if !sheet_names.iter().any(|s| s == &target_sheet) {
        bail!(
            "sheet '{}' not found (available: {})",
            target_sheet,
            sheet_names.join(", ")
        );
    }

    let ext = path
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("")
        .to_ascii_lowercase();
    let (style_reg, xml_meta) = if ext == "xlsx" || ext == "xlsm" {
        let bytes = std::fs::read(path)?;
        (
            StyleRegistry::from_xlsx_bytes(&bytes),
            parse_all_sheets_xml_meta(&bytes).unwrap_or_default(),
        )
    } else {
        (StyleRegistry::default(), BTreeMap::new())
    };

    // Load all values + formulas across every sheet
    type Key = (String, u32, u32);
    let mut values: HashMap<Key, String> = HashMap::new();
    let mut formulas: HashMap<Key, String> = HashMap::new();
    let mut prec_edges: HashMap<Key, Vec<Key>> = HashMap::new();
    let mut dep_edges: HashMap<Key, Vec<Key>> = HashMap::new();
    // Keep range spans separately for accurate reverse dependent lookup even on large ranges
    let mut range_deps: Vec<(Key, String, u32, u32, u32, u32)> = Vec::new();

    for sname in &sheet_names {
        let sheet_xml = xml_meta.get(sname);
        if let Ok(range) = wb.worksheet_range(sname) {
            let (sr, sc) = range.start().unwrap_or((0, 0));
            for (ri, row_slice) in range.rows().enumerate() {
                for (ci, val) in row_slice.iter().enumerate() {
                    if matches!(val, Data::Empty) {
                        continue;
                    }
                    let r = sr + ri as u32 + 1;
                    let c = sc + ci as u32 + 1;
                    let style_idx = sheet_xml
                        .and_then(|sx| sx.cells.get(&(r, c)))
                        .and_then(|m| m.style_idx);
                    let disp = match val {
                        Data::Int(i) => style_reg.format_number_for_style(*i as f64, style_idx),
                        Data::Float(f) => style_reg.format_number_for_style(*f, style_idx),
                        Data::DateTime(dt) => style_reg.format_date_for_style(dt.as_f64(), style_idx),
                        Data::String(s) => s.clone(),
                        Data::Bool(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
                        Data::Error(e) => format!("{e}"),
                        Data::DateTimeIso(s) | Data::DurationIso(s) => s.clone(),
                        Data::Empty => String::new(),
                    };
                    values.insert((sname.clone(), r, c), disp);
                }
            }
        }
        if let Ok(frange) = wb.worksheet_formula(sname) {
            let (sr, sc) = frange.start().unwrap_or((0, 0));
            for (ri, row_slice) in frange.rows().enumerate() {
                for (ci, fstr) in row_slice.iter().enumerate() {
                    if fstr.is_empty() {
                        continue;
                    }
                    let r = sr + ri as u32 + 1;
                    let c = sc + ci as u32 + 1;
                    let key = (sname.clone(), r, c);
                    let full_f = if fstr.starts_with('=') {
                        fstr.clone()
                    } else {
                        format!("={fstr}")
                    };
                    let spans = extract_formula_spans(&full_f, sname);
                    let mut precs = Vec::new();
                    let mut seen_p = BTreeSet::new();
                    for sp in spans {
                        match sp {
                            RefSpan::Cell(ref_s, rr, cc) => {
                                let pk = (ref_s, rr, cc);
                                if seen_p.insert(pk.clone()) {
                                    precs.push(pk.clone());
                                    dep_edges.entry(pk).or_default().push(key.clone());
                                }
                            }
                            RefSpan::Range(ref_s, r1, c1, r2, c2) => {
                                let area = ((r2 - r1 + 1) as usize).saturating_mul((c2 - c1 + 1) as usize);
                                if area <= 250 {
                                    for rr in r1..=r2 {
                                        for cc in c1..=c2 {
                                            let pk = (ref_s.clone(), rr, cc);
                                            if seen_p.insert(pk.clone()) {
                                                // Only expand occupied cells for cleaner trees, unless range is tiny
                                                if area <= 12
                                                    || values.contains_key(&pk)
                                                    || formulas.contains_key(&pk)
                                                {
                                                    precs.push(pk.clone());
                                                }
                                                dep_edges.entry(pk).or_default().push(key.clone());
                                            }
                                        }
                                    }
                                } else {
                                    range_deps.push((key.clone(), ref_s.clone(), r1, c1, r2, c2));
                                    for &(rr, cc) in &[(r1, c1), (r2, c2)] {
                                        let pk = (ref_s.clone(), rr, cc);
                                        if seen_p.insert(pk.clone()) {
                                            precs.push(pk);
                                        }
                                    }
                                }
                            }
                        }
                    }
                    formulas.insert(key.clone(), full_f);
                    prec_edges.insert(key, precs);
                }
            }
        }
    }

    // Helper: fetch all dependents of a cell (direct + large-range containment)
    let get_dependents = |k: &Key| -> Vec<Key> {
        let mut out: Vec<Key> = dep_edges.get(k).cloned().unwrap_or_default();
        for (owner, rs, r1, c1, r2, c2) in &range_deps {
            if &k.0 == rs && k.1 >= *r1 && k.1 <= *r2 && k.2 >= *c1 && k.2 <= *c2 {
                out.push(owner.clone());
            }
        }
        out.sort();
        out.dedup();
        out
    };

    let target_key = (target_sheet.clone(), cref.row, cref.col);
    let mut root_input_keys: BTreeSet<Key> = BTreeSet::new();
    let mut all_prec_set: BTreeSet<Key> = BTreeSet::new();
    let mut all_dep_set: BTreeSet<Key> = BTreeSet::new();

    fn build_prec_tree(
        k: &Key,
        cur_depth: usize,
        max_depth: usize,
        stack: &mut BTreeSet<Key>,
        values: &HashMap<Key, String>,
        formulas: &HashMap<Key, String>,
        prec_edges: &HashMap<Key, Vec<Key>>,
        root_inputs: &mut BTreeSet<Key>,
        visited_all: &mut BTreeSet<Key>,
    ) -> TraceNode {
        let f = formulas.get(k).cloned();
        let val = values.get(k).cloned().unwrap_or_default();
        let is_input = f.is_none();
        if is_input && cur_depth > 0 {
            root_inputs.insert(k.clone());
        }
        if cur_depth > 0 {
            visited_all.insert(k.clone());
        }
        let mut children = Vec::new();
        let mut cycle = false;
        if stack.contains(k) {
            cycle = true;
        } else if cur_depth < max_depth {
            stack.insert(k.clone());
            if let Some(precs) = prec_edges.get(k) {
                for pk in precs.iter().take(40) {
                    // Skip totally empty cells unless they are formulas
                    if !values.contains_key(pk) && !formulas.contains_key(pk) {
                        continue;
                    }
                    children.push(build_prec_tree(
                        pk,
                        cur_depth + 1,
                        max_depth,
                        stack,
                        values,
                        formulas,
                        prec_edges,
                        root_inputs,
                        visited_all,
                    ));
                }
            }
            stack.remove(k);
        }
        TraceNode {
            address: format_cell_addr(&k.0, k.1, k.2),
            sheet: k.0.clone(),
            cell: format_a1(k.1, k.2),
            value: val,
            formula: f,
            is_input,
            cycle,
            children,
        }
    }

    fn build_dep_tree<F>(
        k: &Key,
        cur_depth: usize,
        max_depth: usize,
        stack: &mut BTreeSet<Key>,
        values: &HashMap<Key, String>,
        formulas: &HashMap<Key, String>,
        get_deps: &F,
        visited_all: &mut BTreeSet<Key>,
    ) -> TraceNode
    where
        F: Fn(&Key) -> Vec<Key>,
    {
        let f = formulas.get(k).cloned();
        let is_input = f.is_none();
        let val = values.get(k).cloned().unwrap_or_default();
        if cur_depth > 0 {
            visited_all.insert(k.clone());
        }
        let mut children = Vec::new();
        let mut cycle = false;
        if stack.contains(k) {
            cycle = true;
        } else if cur_depth < max_depth {
            stack.insert(k.clone());
            for dk in get_deps(k).into_iter().take(40) {
                children.push(build_dep_tree(
                    &dk,
                    cur_depth + 1,
                    max_depth,
                    stack,
                    values,
                    formulas,
                    get_deps,
                    visited_all,
                ));
            }
            stack.remove(k);
        }
        TraceNode {
            address: format_cell_addr(&k.0, k.1, k.2),
            sheet: k.0.clone(),
            cell: format_a1(k.1, k.2),
            value: val,
            formula: f,
            is_input,
            cycle,
            children,
        }
    }

    let precedents = if matches!(direction, TraceDirection::Precedents | TraceDirection::Both) {
        let mut stack = BTreeSet::new();
        Some(build_prec_tree(
            &target_key,
            0,
            depth,
            &mut stack,
            &values,
            &formulas,
            &prec_edges,
            &mut root_input_keys,
            &mut all_prec_set,
        ))
    } else {
        None
    };

    let dependents = if matches!(direction, TraceDirection::Dependents | TraceDirection::Both) {
        let mut stack = BTreeSet::new();
        Some(build_dep_tree(
            &target_key,
            0,
            depth,
            &mut stack,
            &values,
            &formulas,
            &get_dependents,
            &mut all_dep_set,
        ))
    } else {
        None
    };

    // Enrich root inputs with left-hand label hint (cell in column A or c-1 on the same row)
    let root_inputs: Vec<RootInput> = root_input_keys
        .into_iter()
        .map(|k| {
            let label_hint = (1..k.2).rev().find_map(|lc| {
                let s = values.get(&(k.0.clone(), k.1, lc))?.trim();
                // Require at least one alphabetic character so formatted currency/percent cells aren't mistaken for labels
                if !s.is_empty() && s.chars().any(|ch| ch.is_ascii_alphabetic()) {
                    Some(s.to_string())
                } else {
                    None
                }
            });
            RootInput {
                address: format_cell_addr(&k.0, k.1, k.2),
                value: values.get(&k).cloned().unwrap_or_default(),
                label_hint,
            }
        })
        .collect();

    Ok(TraceReport {
        path: path.display().to_string(),
        target: format_cell_addr(&target_key.0, target_key.1, target_key.2),
        value: values.get(&target_key).cloned().unwrap_or_default(),
        formula: formulas.get(&target_key).cloned(),
        depth,
        elapsed_ms: t0.elapsed().as_secs_f64() * 1000.0,
        precedents,
        dependents,
        root_inputs,
        total_precedents: all_prec_set.len(),
        total_dependents: all_dep_set.len(),
    })
}

pub fn format_trace_tree(node: &TraceNode, indent: usize, out: &mut String) {
    let prefix = if indent == 0 {
        String::new()
    } else {
        format!("{}└─ ", "  ".repeat(indent - 1))
    };
    let f_part = match &node.formula {
        Some(f) => format!("  {f}"),
        None => "  [input]".to_string(),
    };
    let cyc = if node.cycle { "  [CYCLE]" } else { "" };
    out.push_str(&format!(
        "{prefix}{} = {}{f_part}{cyc}\n",
        node.address, node.value
    ));
    for ch in &node.children {
        format_trace_tree(ch, indent + 1, out);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_extract_refs() {
        let refs = extract_formula_refs("=SUM(B2:B4)+'Assumptions'!$B$2*Model!C5", "DCF");
        assert!(refs.contains(&("DCF".into(), 2, 2)));
        assert!(refs.contains(&("DCF".into(), 4, 2)));
        assert!(refs.contains(&("Assumptions".into(), 2, 2)));
        assert!(refs.contains(&("Model".into(), 5, 3)));
    }
}
