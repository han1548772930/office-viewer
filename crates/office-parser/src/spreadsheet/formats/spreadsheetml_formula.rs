//! SpreadsheetML 2003 stores formulas in the R1C1 mode, as in ONLYOFFICE
//! XlsxFlat/SheetData. Translate at the authoring boundary, not at evaluation.

use std::fmt::Write as _;

const ROWS: i64 = 1_048_576;
const COLUMNS: i64 = 16_384;

fn axis(bytes: &[u8], mut index: usize, base: u32) -> Option<(usize, i64, bool)> {
    if bytes.get(index) == Some(&b'[') {
        let start = index + 1;
        index = start + usize::from(matches!(bytes.get(start), Some(b'+' | b'-')));
        let digits = index;
        while bytes.get(index).is_some_and(u8::is_ascii_digit) {
            index += 1;
        }
        if index == digits || bytes.get(index) != Some(&b']') {
            return None;
        }
        let delta: i64 = std::str::from_utf8(&bytes[start..index])
            .ok()?
            .parse()
            .ok()?;
        return Some((index + 1, i64::from(base).saturating_add(delta), false));
    }
    let start = index;
    while bytes.get(index).is_some_and(u8::is_ascii_digit) {
        index += 1;
    }
    if start == index {
        return Some((index, i64::from(base), false));
    }
    let value: i64 = std::str::from_utf8(&bytes[start..index])
        .ok()?
        .parse()
        .ok()?;
    Some((index, value - 1, true))
}

fn column(mut ordinal: i64) -> String {
    let mut letters = Vec::with_capacity(3);
    while ordinal >= 0 {
        letters.push(char::from(b'A' + (ordinal % 26) as u8));
        ordinal = ordinal / 26 - 1;
    }
    letters.into_iter().rev().collect()
}

fn identifier(character: char) -> bool {
    character.is_alphanumeric() || matches!(character, '_' | '.' | '\\' | '$')
}

fn reference(source: &str, offset: usize, row: u32, col: u32) -> Option<(usize, String)> {
    let input = source.as_bytes();
    let (first, at) = (*input.get(offset)?, offset + 1);
    let on_row = matches!(first, b'R' | b'r');
    if !on_row && !matches!(first, b'C' | b'c')
        || source[..offset].chars().next_back().is_some_and(identifier)
    {
        return None;
    }
    let (mut end, index, absolute) = axis(input, at, if on_row { row } else { col })?;
    let mut second_axis = None;
    if on_row && matches!(input.get(end), Some(b'C' | b'c')) {
        let result = axis(input, end + 1, col)?;
        end = result.0;
        second_axis = Some((result.1, result.2));
    }
    let trailing = source.get(end..)?;
    if trailing.chars().next().is_some_and(identifier)
        || trailing.trim_start().starts_with(['!', '(', '['])
    {
        return None;
    }
    let left_colon = source[..offset].trim_end().ends_with(':');
    let right_colon = trailing.trim_start().starts_with(':');
    if end == at && !left_colon && !right_colon {
        return None;
    }
    let prefix = if absolute { "$" } else { "" };
    if let Some((column_index, col_absolute)) = second_axis {
        if !(0..ROWS).contains(&index) || !(0..COLUMNS).contains(&column_index) {
            return Some((end, "#REF!".into()));
        }
        let col_prefix = if col_absolute { "$" } else { "" };
        return Some((
            end,
            format!("{col_prefix}{}{prefix}{}", column(column_index), index + 1),
        ));
    }
    let limit = if on_row { ROWS } else { COLUMNS };
    if !(0..limit).contains(&index) {
        return Some((end, "#REF!".into()));
    }
    let label = if on_row {
        format!("{prefix}{}", index + 1)
    } else {
        format!("{prefix}{}", column(index))
    };
    if left_colon || right_colon {
        Some((end, label))
    } else {
        Some((end, format!("{label}:{label}")))
    }
}

/// Translate full/axis references without changing strings, names, arguments,
/// quoted sheet titles, external path brackets or the authored equal sign.
pub(super) fn to_a1(source: &str, row: u32, col: u32) -> String {
    let mut out = String::with_capacity(source.len());
    let mut i = 0;
    while i < source.len() {
        let character = source[i..]
            .chars()
            .next()
            .expect("offset is a UTF-8 character boundary");
        if matches!(character, '"' | '\'' | '[') {
            let close = if character == '[' { ']' } else { character };
            let start = i;
            i += 1;
            while i < source.len() {
                let next = source[i..].chars().next().expect("quoted input is UTF-8");
                i += next.len_utf8();
                if next == close {
                    if close != ']' && source[i..].starts_with(close) {
                        i += 1;
                    } else {
                        break;
                    }
                }
            }
            out.push_str(&source[start..i]);
        } else if let Some((end, area)) = reference(source, i, row, col) {
            let _ = write!(out, "{area}");
            i = end;
        } else {
            out.push(character);
            i += character.len_utf8();
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::to_a1;

    #[test]
    fn mixed_r1c1_keeps_strings_and_qualified_names() {
        assert_eq!(
            to_a1(
                "=SUM('R1C1'' West'!R2C3,RC[-2],R[-1]C3,R2:R4,C[-1]:C1,\"R4C5\",RATE)",
                4,
                3
            ),
            "=SUM('R1C1'' West'!$C$2,B5,$C4,$2:$4,C:$A,\"R4C5\",RATE)"
        );
        assert_eq!(
            to_a1("=R[-1]C+Sheet!RC+R1048577C1", 0, 0),
            "=#REF!+Sheet!A1+#REF!"
        );
    }
}
