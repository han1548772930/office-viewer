//! Bounded CSV/TSV grammar shared by Office import and export.
use std::borrow::Cow;

mod separator_directive;

pub const MAX_ROWS: usize = 1_048_576;
pub const MAX_COLUMNS: usize = 16_384;
pub const MAX_FIELDS: usize = 8_000_000;
pub const MAX_BYTES: usize = 256 * 1024 * 1024;

#[derive(Debug, Default, PartialEq, Eq)]
pub struct Extent {
    pub rows: usize,
    pub columns: usize,
    pub fields: usize,
}

fn decode(bytes: &[u8]) -> Result<Cow<'_, str>, String> {
    if bytes.len() > MAX_BYTES {
        return Err("Delimited input exceeds the byte budget".into());
    }
    if bytes.starts_with(&[0xff, 0xfe]) || bytes.starts_with(&[0xfe, 0xff]) {
        let little = bytes[0] == 0xff;
        if (bytes.len() - 2) % 2 != 0 {
            return Err("Incomplete UTF-16 code unit".into());
        }
        let units = bytes[2..].chunks_exact(2).map(|pair| {
            if little {
                u16::from_le_bytes([pair[0], pair[1]])
            } else {
                u16::from_be_bytes([pair[0], pair[1]])
            }
        });
        let mut text = String::new();
        for character in char::decode_utf16(units) {
            let character = character.map_err(|_| "Invalid UTF-16 text")?;
            if text.len().saturating_add(character.len_utf8()) > MAX_BYTES {
                return Err("Decoded UTF-8 text exceeds the byte budget".into());
            }
            text.try_reserve(character.len_utf8())
                .map_err(|_| "Unable to reserve decoded text memory")?;
            text.push(character);
        }
        Ok(Cow::Owned(text))
    } else {
        let bytes = bytes.strip_prefix(&[0xef, 0xbb, 0xbf]).unwrap_or(bytes);
        std::str::from_utf8(bytes)
            .map(Cow::Borrowed)
            .map_err(|_| "CSV/TSV requires UTF-8 or BOM-declared UTF-16".into())
    }
}

/// Emit one field at a time; no second dense cell matrix is retained. Quoting
/// is observable so text values can round-trip without numeric coercion.
pub fn read(
    bytes: &[u8],
    separator: char,
    mut field: impl FnMut(usize, usize, String, bool) -> Result<(), String>,
) -> Result<Extent, String> {
    if separator != ',' && separator != '\t' {
        return Err("Invalid delimited separator".into());
    }
    let text = decode(bytes)?;
    // Office CSV files can declare a delimiter before the actual rows. TSV's
    // explicit tab contract and quoted/later occurrences remain literal data.
    let (separator, text) = if separator == ',' {
        separator_directive::read(&text).unwrap_or((separator, text.as_ref()))
    } else {
        (separator, text.as_ref())
    };
    let mut input = text.chars().peekable();
    let mut value = String::new();
    let (mut row, mut column, mut quoted, mut in_quotes, mut closed, mut pending) =
        (0, 0, false, false, false, false);
    let mut extent = Extent::default();
    let emit = |row: usize,
                column: usize,
                value: &mut String,
                quoted: bool,
                extent: &mut Extent,
                field: &mut dyn FnMut(usize, usize, String, bool) -> Result<(), String>|
     -> Result<(), String> {
        if row >= MAX_ROWS || column >= MAX_COLUMNS {
            return Err("Delimited sheet exceeds Office row/column limits".into());
        }
        extent.fields += 1;
        if extent.fields > MAX_FIELDS {
            return Err("Delimited sheet exceeds the field budget".into());
        }
        extent.rows = row + 1;
        extent.columns = extent.columns.max(column + 1);
        field(row, column, std::mem::take(value), quoted)
    };
    while let Some(ch) = input.next() {
        if ch == '\0' {
            return Err("NUL is not a delimited text character".into());
        }
        if in_quotes {
            if ch == '"' {
                if input.peek() == Some(&'"') {
                    input.next();
                    value.push('"');
                } else {
                    in_quotes = false;
                    closed = true;
                }
            } else {
                value.push(ch);
            }
            continue;
        }
        if ch == separator || ch == '\r' || ch == '\n' {
            emit(row, column, &mut value, quoted, &mut extent, &mut field)?;
            quoted = false;
            closed = false;
            if ch == separator {
                column += 1;
                pending = true;
            } else {
                if ch == '\r' && input.peek() == Some(&'\n') {
                    input.next();
                }
                row += 1;
                column = 0;
                pending = false;
            }
        } else if ch == '"' {
            if closed || !value.is_empty() {
                return Err("Quote must start a delimited field".into());
            }
            quoted = true;
            in_quotes = true;
            pending = true;
        } else {
            if closed {
                return Err("Unexpected character after a quoted field".into());
            }
            value.push(ch);
            pending = true;
        }
    }
    if in_quotes {
        return Err("Unterminated quoted field".into());
    }
    if pending || extent.rows == 0 {
        emit(row, column, &mut value, quoted, &mut extent, &mut field)?;
    }
    Ok(extent)
}

/// A numeric lexical form with no leading zero or precision-losing integer.
pub fn number(text: &str) -> Option<f64> {
    if text.is_empty() || text.trim() != text {
        return None;
    }
    let unsigned = text
        .strip_prefix('-')
        .or_else(|| text.strip_prefix('+'))
        .unwrap_or(text);
    if unsigned.is_empty()
        || !unsigned
            .bytes()
            .all(|ch| ch.is_ascii_digit() || matches!(ch, b'.' | b'e' | b'E' | b'+' | b'-'))
    {
        return None;
    }
    let integer = unsigned.split(['.', 'e', 'E']).next()?;
    if integer.len() > 1 && integer.starts_with('0') {
        return None;
    }
    let value = text.parse::<f64>().ok()?;
    if !value.is_finite() || value.abs() > 9_007_199_254_740_991.0 {
        return None;
    }
    if !unsigned.contains(['.', 'e', 'E']) && integer.len() > 15 {
        return None;
    }
    Some(value)
}

pub fn append_field(
    output: &mut String,
    text: &str,
    separator: char,
    force_quote: bool,
    maximum: usize,
) -> Result<(), String> {
    if separator != ',' && separator != '\t' || text.contains('\0') {
        return Err("Invalid separator or NUL in delimited output".into());
    }
    let quote = force_quote || text.contains([separator, '"', '\r', '\n']);
    let extra = text.len().saturating_add(if quote {
        2 + text.bytes().filter(|ch| *ch == b'"').count()
    } else {
        0
    });
    if output.len().saturating_add(extra) > maximum {
        return Err("Delimited output exceeds the byte budget".into());
    }
    if quote {
        output.push('"');
    }
    for ch in text.chars() {
        if ch == '"' {
            output.push('"');
        }
        output.push(ch);
    }
    if quote {
        output.push('"');
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn office_csv_directives_respect_decoding_and_do_not_consume_literal_rows() {
        let source = "sep=😀\r\n\"a😀b\"😀中\r\n";
        for little in [true, false] {
            let mut bytes = if little {
                vec![0xff, 0xfe]
            } else {
                vec![0xfe, 0xff]
            };
            for unit in source.encode_utf16() {
                bytes.extend(if little {
                    unit.to_le_bytes()
                } else {
                    unit.to_be_bytes()
                });
            }
            let mut cells = Vec::new();
            let extent = read(&bytes, ',', |row, col, value, quoted| {
                cells.push((row, col, value, quoted));
                Ok(())
            })
            .expect("BOM decoding must precede Unicode delimiter recognition");
            assert_eq!(
                extent,
                Extent {
                    rows: 1,
                    columns: 2,
                    fields: 2
                }
            );
            assert_eq!(
                cells,
                [(0, 0, "a😀b".into(), true), (0, 1, "中".into(), false)]
            );
        }
        for (bytes, separator, first, rows, columns) in [
            (b"\xef\xbb\xbfsep=;\na;b".as_slice(), ',', "a", 1, 2),
            (b"\"sep=;\"\nx,y".as_slice(), ',', "sep=;", 2, 2),
            (b"sep=;notes\nx,y".as_slice(), ',', "sep=;notes", 2, 2),
            (b"first\nsep=;\nx,y".as_slice(), ',', "first", 3, 2),
            (b"sep=;\na\tb".as_slice(), '\t', "sep=;", 2, 2),
        ] {
            let mut values = Vec::new();
            let extent = read(bytes, separator, |_, _, value, _| {
                values.push(value);
                Ok(())
            })
            .expect("literal text and the explicit TSV contract must remain readable");
            assert_eq!(values[0], first);
            assert_eq!((extent.rows, extent.columns), (rows, columns));
        }
    }
    #[test]
    fn quoted_newlines_escaped_quotes_and_trailing_blanks() {
        let mut cells = Vec::new();
        let extent = read(
            b"name,\"x\r\ny\",\"a\"\"b\",\r\n1,2,,\r\n",
            ',',
            |r, c, v, q| {
                cells.push((r, c, v, q));
                Ok(())
            },
        )
        .unwrap();
        assert_eq!(
            extent,
            Extent {
                rows: 2,
                columns: 4,
                fields: 8
            }
        );
        assert_eq!(cells[1], (0, 1, "x\r\ny".into(), true));
        assert_eq!(cells[2].2, "a\"b");
        assert_eq!(cells[7].2, "");
    }
    #[test]
    fn utf16_and_malformed_grammar() {
        for little in [true, false] {
            let mut bytes = if little {
                vec![255, 254]
            } else {
                vec![254, 255]
            };
            for unit in "中\t\"😀\"\n".encode_utf16() {
                bytes.extend(if little {
                    unit.to_le_bytes()
                } else {
                    unit.to_be_bytes()
                });
            }
            let mut values = Vec::new();
            read(&bytes, '\t', |_, _, value, _| {
                values.push(value);
                Ok(())
            })
            .unwrap();
            assert_eq!(values, ["中", "😀"]);
        }
        for bytes in [b"\"broken".as_slice(), b"\"a\"x", b"a\"b", &[0xff]] {
            assert!(read(bytes, ',', |_, _, _, _| Ok(())).is_err());
        }
        assert_eq!(number("0012"), None);
        assert_eq!(number("9007199254740992"), None);
        assert_eq!(number("1e2"), Some(100.0));
        assert_eq!(number("Infinity"), None);
    }
}
