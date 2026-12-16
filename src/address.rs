use anyhow::{Result, bail};

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CellRef {
    pub sheet: Option<String>,
    pub row: u32,
    pub col: u32,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RangeRef {
    pub sheet: Option<String>,
    pub start_row: u32,
    pub start_col: u32,
    pub end_row: u32,
    pub end_col: u32,
}

pub fn col_to_letters(mut col: u32) -> String {
    let mut out = Vec::new();
    while col > 0 {
        let rem = (col - 1) % 26;
        out.push((b'A' + rem as u8) as char);
        col = (col - 1) / 26;
    }
    out.into_iter().rev().collect()
}

pub fn letters_to_col(s: &str) -> Result<u32> {
    if s.is_empty() {
        bail!("empty column label");
    }
    let mut col: u32 = 0;
    for ch in s.chars() {
        if !ch.is_ascii_alphabetic() {
            bail!("invalid column character '{ch}' in '{s}'");
        }
        let digit = (ch.to_ascii_uppercase() as u8 - b'A' + 1) as u32;
        col = col
            .checked_mul(26)
            .and_then(|c| c.checked_add(digit))
            .ok_or_else(|| anyhow::anyhow!("column overflow in '{s}'"))?;
    }
    if col == 0 {
        bail!("column index must be >= 1");
    }
    Ok(col)
}

pub fn format_a1(row: u32, col: u32) -> String {
    format!("{}{}", col_to_letters(col), row)
}

pub fn parse_a1_coords(token: &str) -> Result<(u32, u32)> {
    let cleaned = token.trim().replace('$', "");
    let idx = cleaned
        .find(|c: char| c.is_ascii_digit())
        .ok_or_else(|| anyhow::anyhow!("invalid cell reference '{token}': missing row number"))?;
    let (col_part, row_part) = cleaned.split_at(idx);
    let col = letters_to_col(col_part)?;
    let row: u32 = row_part
        .parse()
        .map_err(|_| anyhow::anyhow!("invalid row number in '{token}'"))?;
    if row == 0 {
        bail!("row number must be >= 1 in '{token}'");
    }
    Ok((row, col))
}

fn split_sheet_prefix(input: &str) -> (Option<String>, &str) {
    let trimmed = input.trim();
    if let Some(rest) = trimmed.strip_prefix('\'') {
        // Handle quoted sheet name like 'Q1 Revenue'!A1:C10 (escaped quotes are '')
        let bytes = rest.as_bytes();
        let mut i = 0;
        let mut sheet = String::new();
        while i < bytes.len() {
            if bytes[i] == b'\'' {
                if i + 1 < bytes.len() && bytes[i + 1] == b'\'' {
                    sheet.push('\'');
                    i += 2;
                    continue;
                }
                if i + 1 < bytes.len() && bytes[i + 1] == b'!' {
                    return (Some(sheet), &rest[i + 2..]);
                }
                break;
            }
            sheet.push(bytes[i] as char);
            i += 1;
        }
    }
    if let Some((sheet, rest)) = trimmed.split_once('!') {
        let s = sheet.trim().trim_matches('\'').to_string();
        return (Some(s), rest.trim());
    }
    (None, trimmed)
}

pub fn parse_cell_ref(input: &str) -> Result<CellRef> {
    let (sheet, coord_str) = split_sheet_prefix(input);
    let (row, col) = parse_a1_coords(coord_str)?;
    Ok(CellRef { sheet, row, col })
}

pub fn parse_range_ref(input: &str) -> Result<RangeRef> {
    let trimmed = input.trim();
    let (sheet, rest) = split_sheet_prefix(trimmed);

    // If caller passed just a sheet name without '!' and without valid A1 coordinates, treat as whole sheet sentinel
    if sheet.is_none() && !trimmed.contains(':') && parse_a1_coords(trimmed).is_err() {
        return Ok(RangeRef {
            sheet: Some(trimmed.trim_matches('\'').to_string()),
            start_row: 1,
            start_col: 1,
            end_row: 0, // 0 means "full used range"
            end_col: 0,
        });
    }

    if rest.is_empty() {
        return Ok(RangeRef {
            sheet,
            start_row: 1,
            start_col: 1,
            end_row: 0,
            end_col: 0,
        });
    }

    if let Some((a, b)) = rest.split_once(':') {
        let (r1, c1) = parse_a1_coords(a)?;
        let (r2, c2) = parse_a1_coords(b)?;
        Ok(RangeRef {
            sheet,
            start_row: r1.min(r2),
            start_col: c1.min(c2),
            end_row: r1.max(r2),
            end_col: c1.max(c2),
        })
    } else {
        let (r, c) = parse_a1_coords(rest)?;
        Ok(RangeRef {
            sheet,
            start_row: r,
            start_col: c,
            end_row: r,
            end_col: c,
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_col_roundtrip() {
        for c in [1, 2, 26, 27, 52, 53, 702, 703, 16384] {
            let s = col_to_letters(c);
            assert_eq!(letters_to_col(&s).unwrap(), c);
        }
        assert_eq!(col_to_letters(1), "A");
        assert_eq!(col_to_letters(27), "AA");
        assert_eq!(col_to_letters(16384), "XFD");
    }

    #[test]
    fn test_parse_refs() {
        let c = parse_cell_ref("'Q1 Revenue'!$B$12").unwrap();
        assert_eq!(c.sheet.as_deref(), Some("Q1 Revenue"));
        assert_eq!((c.row, c.col), (12, 2));

        let r = parse_range_ref("Model!A1:D10").unwrap();
        assert_eq!(r.sheet.as_deref(), Some("Model"));
        assert_eq!((r.start_row, r.start_col, r.end_row, r.end_col), (1, 1, 10, 4));
    }
}
