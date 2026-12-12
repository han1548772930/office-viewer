//! PDF transport filters preceding an image codec. ISO 32000-1 sections
//! 7.3.8.2, 7.4.2, 7.4.3 and 7.4.5. See PDF-PORT-NOTICE.
use lopdf::{Dictionary, Object, Stream};

use super::{ImageBudget, UNSUPPORTED};
use crate::document::page_tree::PdfError;

fn space(byte: &u8) -> bool {
    matches!(*byte, 0 | 9 | 10 | 12 | 13 | 32)
}

fn hex(bytes: &[u8], mut emit: impl FnMut(&[u8])) -> Result<(), PdfError> {
    let mut high = None;
    for (index, &byte) in bytes.iter().enumerate() {
        if space(&byte) { continue; }
        if byte == b'>' {
            if let Some(value) = high { emit(&[value]); }
            return tail(&bytes[index + 1..]);
        }
        let nibble = char::from(byte).to_digit(16).ok_or(UNSUPPORTED)? as u8;
        if let Some(value) = high.take() { emit(&[value | nibble]); }
        else { high = Some(nibble << 4); }
    }
    Err(UNSUPPORTED)
}

fn tail(bytes: &[u8]) -> Result<(), PdfError> {
    if bytes.iter().all(space) { Ok(()) } else { Err(UNSUPPORTED) }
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
                    for _ in digits..5 { value = value * 85 + 84; }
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
    let cost = input.len().checked_mul(2).ok_or(PdfError::Limit)?;
    budget.visits_left = budget.visits_left.checked_sub(cost).ok_or(PdfError::Limit)?;
    let mut size = 0_usize;
    pass(name, input, |part| size = size.saturating_add(part.len()))?;
    budget.bytes_left = budget.bytes_left.checked_sub(size).ok_or(PdfError::Limit)?;
    let mut bytes = Vec::with_capacity(size);
    pass(name, input, |part| bytes.extend_from_slice(part))?;
    Ok(bytes)
}

/// Return only the terminal codec and its own parameter dictionary. Image
/// dimensions, mask references and colour metadata stay on the source stream.
pub(super) fn terminal(stream: &Stream, budget: &mut ImageBudget) -> Result<Option<Stream>, PdfError> {
    let Ok(Object::Array(filters)) = stream.dict.get(b"Filter") else { return Ok(None) };
    if filters.len() < 2 { return Ok(None); }
    if filters.len() > 8 { return Err(PdfError::Limit); }
    let (last, wrappers) = filters.split_last().ok_or(UNSUPPORTED)?;
    let params = match stream.dict.get(b"DecodeParms") {
        Err(_) | Ok(Object::Null) => None,
        Ok(Object::Array(values)) if values.len() == filters.len() => {
            let (last, preceding) = values.split_last().ok_or(UNSUPPORTED)?;
            if !preceding.iter().all(|item| matches!(item, Object::Null)) { return Err(UNSUPPORTED); }
            (!matches!(last, Object::Null)).then_some(last)
        }
        _ => return Err(UNSUPPORTED),
    };
    if wrappers.iter().any(|item| !matches!(item.as_name(), Ok(b"ASCIIHexDecode" | b"AHx" | b"ASCII85Decode" | b"A85" | b"RunLengthDecode" | b"RL"))) {
        // Keep bounded lossless chains with no parameters on the existing path.
        return if params.is_none() && !stream.dict.has(b"DecodeParms") { Ok(None) } else { Err(UNSUPPORTED) };
    }
    let name = last.as_name()?;
    if !matches!(name, b"CCITTFaxDecode" | b"CCF" | b"LZWDecode" | b"LZW" | b"FlateDecode" | b"Fl" | b"DCTDecode" | b"DCT"
        | b"ASCIIHexDecode" | b"AHx" | b"ASCII85Decode" | b"A85" | b"RunLengthDecode" | b"RL") {
        return Err(UNSUPPORTED);
    }
    let mut dict = Dictionary::new();
    dict.set("Filter", Object::Name(name.to_vec()));
    if let Some(params) = params {
        let fields = params.as_dict()?;
        let fax = matches!(name, b"CCITTFaxDecode" | b"CCF");
        if fields.len() > (if fax { 8 } else { 5 }) || fields.iter().any(|(key, value)| {
            key.len() > (if fax { 22 } else { 16 })
                || !(matches!(value, Object::Integer(_)) || fax && matches!(value, Object::Boolean(_)))
        }) {
            return Err(UNSUPPORTED);
        }
        dict.set("DecodeParms", params.clone());
    }
    let mut decoded = None;
    for filter in wrappers {
        let input = decoded.as_deref().unwrap_or(stream.content.as_slice());
        decoded = Some(unwrap(filter.as_name()?, input, budget)?);
    }
    Ok(Some(Stream::new(dict, decoded.ok_or(UNSUPPORTED)?)))
}

#[cfg(test)]
mod tests {
    use super::{ImageBudget, unwrap};

    #[test]
    fn transport_checks_end_markers_groups_overflow_and_budget() {
        let mut budget = ImageBudget::new(1 << 20);
        assert_eq!(unwrap(b"AHx", b"4 1 c>\n", &mut budget).unwrap(), [65, 192]);
        assert_eq!(unwrap(b"A85", b"z 87cURDZ~>", &mut budget).unwrap().as_slice(), b"\0\0\0\0Hello");
        assert_eq!(unwrap(b"RL", &[1, 1, 2, 255, 3, 128], &mut budget).unwrap(), [1,2,3,3]);
        for input in [b"!~>".as_slice(), b"!z~>", b"uuuuu~>", b"z~>data", b"z", b"z~ >"] {
            assert!(unwrap(b"A85", input, &mut budget).is_err());
        }
        for input in [b"42".as_slice(), b"4g>", b"42>41"] {
            assert!(unwrap(b"AHx", input, &mut budget).is_err());
        }
        assert!(unwrap(b"RL", &[129, 1, 128], &mut ImageBudget::new(1024)).is_err());
        assert!(unwrap(b"RL", &[2, 1, 128], &mut budget).is_err());
    }
}
