//! PDF transport filters preceding an image codec. ISO 32000-1 sections
//! 7.3.8.2, 7.4.2, 7.4.3, 7.4.4 and 7.4.5. See PDF-PORT-NOTICE.
use std::borrow::Cow;

use lopdf::{Dictionary, Document, Object, Stream};

use super::{ImageBudget, UNSUPPORTED};
use crate::document::page_tree::PdfError;

fn space(byte: &u8) -> bool {
    matches!(*byte, 0 | 9 | 10 | 12 | 13 | 32)
}

fn hex(bytes: &[u8], mut emit: impl FnMut(&[u8])) -> Result<(), PdfError> {
    let mut high = None;
    for (index, &byte) in bytes.iter().enumerate() {
        if space(&byte) {
            continue;
        }
        if byte == b'>' {
            if let Some(value) = high {
                emit(&[value]);
            }
            return tail(&bytes[index + 1..]);
        }
        let nibble = char::from(byte).to_digit(16).ok_or(UNSUPPORTED)? as u8;
        if let Some(value) = high.take() {
            emit(&[value | nibble]);
        } else {
            high = Some(nibble << 4);
        }
    }
    Err(UNSUPPORTED)
}

fn tail(bytes: &[u8]) -> Result<(), PdfError> {
    if bytes.iter().all(space) {
        Ok(())
    } else {
        Err(UNSUPPORTED)
    }
}

fn ascii85(bytes: &[u8], mut emit: impl FnMut(&[u8])) -> Result<(), PdfError> {
    let mut value = 0_u64;
    let mut digits = 0;
    for (index, &byte) in bytes.iter().enumerate() {
        match byte {
            b'!'..=b'u' => {
                value = value * 85 + u64::from(byte - b'!');
                digits += 1;
                if digits == 5 {
                    emit(&u32::try_from(value).map_err(|_| UNSUPPORTED)?.to_be_bytes());
                    digits = 0;
                    value = 0;
                }
            }
            b'z' if digits == 0 => emit(&[0; 4]),
            b'~' if digits != 1 && bytes.get(index + 1) == Some(&b'>') => {
                if digits > 1 {
                    for _ in digits..5 {
                        value = value * 85 + 84;
                    }
                    let last = u32::try_from(value).map_err(|_| UNSUPPORTED)?.to_be_bytes();
                    emit(&last[..digits - 1]);
                }
                return tail(&bytes[index + 2..]);
            }
            _ if space(&byte) => {}
            _ => return Err(UNSUPPORTED),
        }
    }
    Err(UNSUPPORTED)
}

fn run_length(mut bytes: &[u8], mut emit: impl FnMut(&[u8])) -> Result<(), PdfError> {
    while let Some((&code, rest)) = bytes.split_first() {
        match code {
            128 => return tail(rest),
            0..=127 => {
                let count = usize::from(code) + 1;
                emit(rest.get(..count).ok_or(UNSUPPORTED)?);
                bytes = &rest[count..];
            }
            _ => {
                let (&byte, rest) = rest.split_first().ok_or(UNSUPPORTED)?;
                emit(&[byte; 128][..257 - usize::from(code)]);
                bytes = rest;
            }
        }
    }
    Err(UNSUPPORTED)
}

fn pass(name: &[u8], input: &[u8], emit: impl FnMut(&[u8])) -> Result<(), PdfError> {
    match name {
        b"ASCIIHexDecode" | b"AHx" => hex(input, emit),
        b"ASCII85Decode" | b"A85" => ascii85(input, emit),
        b"RunLengthDecode" | b"RL" => run_length(input, emit),
        _ => Err(UNSUPPORTED),
    }
}

/// Count before allocating. The intermediate compressed payload can exceed
/// both the transport length (z, runs) and the eventual scanline length.
fn unwrap(name: &[u8], input: &[u8], budget: &mut ImageBudget) -> Result<Vec<u8>, PdfError> {
    decode_transport(name, input, None, budget)
}

/// Borrow the original bytes for a single codec. Only a real intermediate
/// decoding step owns a new buffer. Never clone an indirect stream or array.
pub(super) struct Terminal<'a> {
    pub name: &'a [u8],
    pub params: Option<Object>,
    pub bytes: Cow<'a, [u8]>,
}

fn resolve_parameters(
    document: &Document,
    raw: Option<&Object>,
    name: &[u8],
) -> Result<Option<Object>, PdfError> {
    let Some(raw) = raw else { return Ok(None) };
    let value = document.dereference(raw)?.1;
    if matches!(value, Object::Null) {
        return Ok(None);
    }
    let fields = value.as_dict()?;
    let fax = matches!(name, b"CCITTFaxDecode" | b"CCF");
    if fields.len() > (if fax { 8 } else { 5 }) {
        return Err(UNSUPPORTED);
    }
    let mut params = Dictionary::new();
    for (key, field) in fields.iter() {
        if key.len() > (if fax { 22 } else { 16 }) {
            return Err(UNSUPPORTED);
        }
        let value = document.dereference(field)?.1;
        if !matches!(value, Object::Integer(_)) && !(fax && matches!(value, Object::Boolean(_))) {
            return Err(UNSUPPORTED);
        }
        params.set(key.clone(), value.clone());
    }
    Ok(Some(Object::Dictionary(params)))
}

pub(super) fn terminal<'a>(
    document: &'a Document,
    stream: &'a Stream,
    budget: &mut ImageBudget,
) -> Result<Terminal<'a>, PdfError> {
    let filter = stream
        .dict
        .get(b"Filter")
        .ok()
        .map(|value| document.dereference(value))
        .transpose()?
        .map(|(_, value)| value);
    let params = stream
        .dict
        .get(b"DecodeParms")
        .ok()
        .map(|value| document.dereference(value))
        .transpose()?
        .map(|(_, value)| value);
    let filters = match filter {
        Some(Object::Array(values)) if values.len() > 8 => return Err(PdfError::Limit),
        Some(Object::Array(values)) if !values.is_empty() => values.as_slice(),
        Some(value @ Object::Name(_)) => std::slice::from_ref(value),
        None | Some(Object::Null) if matches!(params, None | Some(Object::Null)) => {
            return Ok(Terminal {
                name: b"",
                params: None,
                bytes: Cow::Borrowed(&stream.content),
            });
        }
        _ => return Err(UNSUPPORTED),
    };
    let params = match params {
        None | Some(Object::Null) => None,
        Some(Object::Array(values)) if values.len() == filters.len() => Some(values.as_slice()),
        Some(value @ Object::Dictionary(_)) if filters.len() == 1 => {
            Some(std::slice::from_ref(value))
        }
        _ => return Err(UNSUPPORTED),
    };
    let mut bytes: Cow<'a, [u8]> = Cow::Borrowed(&stream.content);
    for (index, filter) in filters.iter().enumerate() {
        let name = document.dereference(filter)?.1.as_name()?;
        if name.is_empty() {
            return Err(UNSUPPORTED);
        }
        let fields = resolve_parameters(document, params.map(|values| &values[index]), name)?;
        if index + 1 == filters.len() {
            return Ok(Terminal {
                name,
                params: fields,
                bytes,
            });
        }
        bytes = Cow::Owned(match name {
            b"FlateDecode" | b"Fl" | b"LZWDecode" | b"LZW" => {
                super::predictor::decode_wrapper(name, fields.as_ref(), &bytes, budget)?
            }
            _ if fields.is_none() => unwrap(name, &bytes, budget)?,
            _ => return Err(UNSUPPORTED),
        });
    }
    Err(UNSUPPORTED)
}

/// The image grid is already charged by the caller. Count before allocating
/// and validate the EOD even when the expected sample count has been reached.
pub(super) fn decode_transport(
    name: &[u8],
    input: &[u8],
    expected: Option<usize>,
    budget: &mut ImageBudget,
) -> Result<Vec<u8>, PdfError> {
    let cost = input.len().checked_mul(2).ok_or(PdfError::Limit)?;
    budget.visits_left = budget
        .visits_left
        .checked_sub(cost)
        .ok_or(PdfError::Limit)?;
    let mut size = 0_usize;
    pass(name, input, |part| size = size.saturating_add(part.len()))?;
    if let Some(expected) = expected {
        if size != expected {
            return Err(UNSUPPORTED);
        }
    } else {
        budget.bytes_left = budget.bytes_left.checked_sub(size).ok_or(PdfError::Limit)?;
    }
    let mut bytes = Vec::with_capacity(size);
    pass(name, input, |part| bytes.extend_from_slice(part))?;
    Ok(bytes)
}

#[cfg(test)]
mod tests {
    use super::{ImageBudget, unwrap};

    #[test]
    fn transport_checks_end_markers_groups_overflow_and_budget() {
        let mut budget = ImageBudget::new(1 << 20);
        assert_eq!(unwrap(b"AHx", b"4 1 c>\n", &mut budget).unwrap(), [65, 192]);
        assert_eq!(
            unwrap(b"A85", b"z 87cURDZ~>", &mut budget)
                .unwrap()
                .as_slice(),
            b"\0\0\0\0Hello"
        );
        assert_eq!(
            unwrap(b"RL", &[1, 1, 2, 255, 3, 128], &mut budget).unwrap(),
            [1, 2, 3, 3]
        );
        for input in [
            b"!~>".as_slice(),
            b"!z~>",
            b"uuuuu~>",
            b"z~>data",
            b"z",
            b"z~ >",
        ] {
            assert!(unwrap(b"A85", input, &mut budget).is_err());
        }
        for input in [b"42".as_slice(), b"4g>", b"42>41"] {
            assert!(unwrap(b"AHx", input, &mut budget).is_err());
        }
        assert!(unwrap(b"RL", &[129, 1, 128], &mut ImageBudget::new(1024)).is_err());
        assert!(unwrap(b"RL", &[2, 1, 128], &mut budget).is_err());
    }
}
