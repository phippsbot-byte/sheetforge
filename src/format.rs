use std::collections::HashMap;
use std::io::{Cursor, Read};

use quick_xml::Reader;
use quick_xml::events::Event;
use zip::ZipArchive;

#[derive(Debug, Clone, Default)]
pub struct StyleRegistry {
    /// numFmtId -> format code string
    pub num_fmts: HashMap<u32, String>,
    /// cellXfs index (s attribute) -> numFmtId
    pub xf_to_num_fmt: Vec<u32>,
}

impl StyleRegistry {
    pub fn from_xlsx_bytes(bytes: &[u8]) -> Self {
        let mut reg = Self::with_builtin_formats();
        let Ok(mut archive) = ZipArchive::new(Cursor::new(bytes)) else {
            return reg;
        };
        let Ok(mut file) = archive.by_name("xl/styles.xml") else {
            return reg;
        };
        let mut xml = String::new();
        if file.read_to_string(&mut xml).is_err() {
            return reg;
        }

        let mut reader = Reader::from_str(&xml);
        let mut buf = Vec::new();
        let mut in_cell_xfs = false;

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(e)) => match e.local_name().as_ref() {
                    b"cellXfs" => in_cell_xfs = true,
                    b"xf" if in_cell_xfs => {
                        let mut id = 0u32;
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == b"numFmtId"
                                && let Ok(v) = attr.unescape_value()
                                && let Ok(n) = v.parse::<u32>()
                            {
                                id = n;
                            }
                        }
                        reg.xf_to_num_fmt.push(id);
                    }
                    b"numFmt" => parse_num_fmt_attrs(&e, &mut reg.num_fmts),
                    _ => {}
                },
                Ok(Event::Empty(e)) => match e.local_name().as_ref() {
                    b"numFmt" => parse_num_fmt_attrs(&e, &mut reg.num_fmts),
                    b"xf" if in_cell_xfs => {
                        let mut id = 0u32;
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == b"numFmtId"
                                && let Ok(v) = attr.unescape_value()
                                && let Ok(n) = v.parse::<u32>()
                            {
                                id = n;
                            }
                        }
                        reg.xf_to_num_fmt.push(id);
                    }
                    _ => {}
                },
                Ok(Event::End(e)) => {
                    if e.local_name().as_ref() == b"cellXfs" {
                        in_cell_xfs = false;
                    }
                }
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
        m.insert(37, "#,##0;(#,##0)".into());
        m.insert(38, "#,##0;[Red](#,##0)".into());
        m.insert(39, "#,##0.00;(#,##0.00)".into());
        m.insert(40, "#,##0.00;[Red](#,##0.00)".into());
        m.insert(44, "$#,##0.00;($#,##0.00)".into());
        Self {
            num_fmts: m,
            xf_to_num_fmt: Vec::new(),
        }
    }

    pub fn format_code_for_style(&self, style_idx: usize) -> Option<&str> {
        let fmt_id = *self.xf_to_num_fmt.get(style_idx)?;
        self.num_fmts.get(&fmt_id).map(|s| s.as_str())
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
    let use_parens = negative && cleaned.contains('(') && cleaned.contains(')');
    let is_percent = cleaned.contains('%');
    let currency_prefix = if cleaned.contains('$') {
        "$"
    } else if cleaned.contains('€') {
        "€"
    } else if cleaned.contains('£') {
        "£"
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
