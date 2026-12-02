//! Encoded-resource checks at the shared author DTO boundary. No browser decode.
use super::{fail, number, text};
use base64::{Engine, engine::general_purpose::STANDARD};
use serde_json::{Map, Value};

const MAX_BYTES: usize = 5 * 1024 * 1024;
pub(super) fn header(bytes: &[u8]) -> Result<(&'static str, u32, u32), String> {
    let invalid = || fail("invalid encoded author image header");
    let result = if bytes.len() >= 33 && bytes.starts_with(b"\x89PNG\r\n\x1a\n") && &bytes[12..16] == b"IHDR" {
        ("image/png", u32::from_be_bytes(bytes[16..20].try_into().map_err(|_| invalid())?), u32::from_be_bytes(bytes[20..24].try_into().map_err(|_| invalid())?))
    } else if bytes.len() >= 10 && (bytes.starts_with(b"GIF87a") || bytes.starts_with(b"GIF89a")) {
        ("image/gif", u32::from(u16::from_le_bytes([bytes[6], bytes[7]])), u32::from(u16::from_le_bytes([bytes[8], bytes[9]])))
    } else if bytes.len() >= 26 && bytes.starts_with(b"BM") {
        let dib = u32::from_le_bytes(bytes[14..18].try_into().map_err(|_| invalid())?);
        if dib == 12 { ("image/bmp", u32::from(u16::from_le_bytes([bytes[18], bytes[19]])), u32::from(u16::from_le_bytes([bytes[20], bytes[21]]))) }
        else if dib >= 40 && bytes.len() >= 54 {
            let width = i32::from_le_bytes(bytes[18..22].try_into().map_err(|_| invalid())?);
            let height = i32::from_le_bytes(bytes[22..26].try_into().map_err(|_| invalid())?);
            ("image/bmp", u32::try_from(width).map_err(|_| invalid())?, height.unsigned_abs())
        } else { return Err(invalid()); }
    } else if bytes.len() >= 3 && bytes.starts_with(b"\xff\xd8\xff") {
        let mut offset = 2usize; let mut dimensions = None;
        while offset + 3 < bytes.len() {
            if bytes[offset] != 0xff { break; }
            while offset < bytes.len() && bytes[offset] == 0xff { offset += 1; }
            if offset >= bytes.len() { break; }
            let marker = bytes[offset]; offset += 1;
            if marker == 0xd8 || marker == 0x01 || (0xd0..=0xd7).contains(&marker) { continue; }
            if marker == 0xda || marker == 0xd9 { break; }
            if offset + 2 > bytes.len() { break; }
            let length = usize::from(u16::from_be_bytes([bytes[offset], bytes[offset + 1]]));
            if length < 2 || offset + length > bytes.len() { break; }
            if ((0xc0..=0xc3).contains(&marker) || (0xc5..=0xc7).contains(&marker) || (0xc9..=0xcb).contains(&marker) || (0xcd..=0xcf).contains(&marker)) && length >= 8 {
                dimensions = Some((u32::from(u16::from_be_bytes([bytes[offset + 5], bytes[offset + 6]])), u32::from(u16::from_be_bytes([bytes[offset + 3], bytes[offset + 4]])))); break;
            }
            offset += length;
        }
        let (width, height) = dimensions.ok_or_else(invalid)?; ("image/jpeg", width, height)
    } else if bytes.len() >= 20 && bytes.starts_with(b"RIFF") && &bytes[8..12] == b"WEBP" {
        let end = usize::try_from(u32::from_le_bytes(bytes[4..8].try_into().map_err(|_| invalid())?)).map_err(|_| invalid())?.checked_add(8).ok_or_else(invalid)?;
        if end > bytes.len() || end < 20 { return Err(invalid()); }
        let mut offset = 12usize; let mut dimensions = None;
        let uint24 = |index: usize| u32::from(bytes[index]) + (u32::from(bytes[index + 1]) << 8) + (u32::from(bytes[index + 2]) << 16);
        while offset + 8 <= end {
            let length = usize::try_from(u32::from_le_bytes(bytes[offset + 4..offset + 8].try_into().map_err(|_| invalid())?)).map_err(|_| invalid())?;
            let start = offset + 8; let next = start.checked_add(length).and_then(|value| value.checked_add(length & 1)).filter(|value| *value > offset && *value <= end).ok_or_else(invalid)?;
            if dimensions.is_none() {
                dimensions = match &bytes[offset..offset + 4] {
                    b"VP8X" if length >= 10 => Some((uint24(start + 4) + 1, uint24(start + 7) + 1)),
                    b"VP8 " if length >= 10 && &bytes[start + 3..start + 6] == b"\x9d\x01\x2a" => Some((u32::from(u16::from_le_bytes([bytes[start + 6], bytes[start + 7]]) & 0x3fff), u32::from(u16::from_le_bytes([bytes[start + 8], bytes[start + 9]]) & 0x3fff))),
                    b"VP8L" if length >= 5 && bytes[start] == 0x2f => Some((1 + u32::from(bytes[start + 1]) + ((u32::from(bytes[start + 2]) & 0x3f) << 8), 1 + (u32::from(bytes[start + 2]) >> 6) + (u32::from(bytes[start + 3]) << 2) + ((u32::from(bytes[start + 4]) & 0xf) << 10))),
                    _ => None,
                };
            }
            offset = next;
        }
        let (width, height) = dimensions.ok_or_else(invalid)?;
        ("image/webp", width, height)
    } else { return Err(invalid()); };
    if result.1 == 0 || result.2 == 0 || u64::from(result.1) * u64::from(result.2) > 16_777_216 { return Err(fail("author image exceeds decoded pixel budget")); }
    Ok(result)
}

pub(super) fn validate_resource(resource: &Map<String, Value>, source: &str) -> Result<(), String> {
    if resource.get("source").and_then(Value::as_str) != Some(source) || source.encode_utf16().count() > MAX_BYTES.div_ceil(3) * 4 + 128
        || text(resource, "id", 255)?.trim().is_empty() { return Err(fail("invalid embedded resource identity")); }
    if resource.contains_key("name") { text(resource, "name", 4096)?; }
    let mime = text(resource, "mimeType", 16)?;
    if !["image/png", "image/jpeg", "image/gif", "image/bmp", "image/webp"].contains(&mime) { return Err(fail("invalid resource MIME type")); }
    let width = number(resource, "width", 1.0, 16_777_216.0)?;
    let height = number(resource, "height", 1.0, 16_777_216.0)?;
    let length = number(resource, "byteLength", 0.0, MAX_BYTES as f64)?;
    if width * height > 16_777_216.0 || length.fract() != 0.0 { return Err(fail("invalid resource dimensions or byte length")); }
    for key in ["scaleX", "scaleY"] { if resource.contains_key(key) { number(resource, key, 0.001, 1000.0)?; } }
    if resource.get("metadata").is_some_and(|value| !value.is_object()) { return Err(fail("invalid resource metadata")); }
    if source.get(..5).is_some_and(|prefix| prefix.eq_ignore_ascii_case("data:")) {
        let (declaration, encoded) = source.split_once(',').ok_or_else(|| fail("invalid resource data URL"))?;
        let declaration = declaration.to_ascii_lowercase();
        let actual_mime = declaration.strip_prefix("data:").and_then(|value| value.strip_suffix(";base64")).ok_or_else(|| fail("invalid resource data MIME"))?;
        let actual_mime = if actual_mime == "image/jpg" { "image/jpeg" } else { actual_mime };
        let bytes = STANDARD.decode(encoded).map_err(|error| fail(&error.to_string()))?;
        if bytes.is_empty() || bytes.len() > MAX_BYTES || bytes.len() as f64 != length { return Err(fail("resource bytes do not match the author declaration")); }
        let (actual, actual_width, actual_height) = header(&bytes)?;
        if actual != mime || actual != actual_mime || f64::from(actual_width) != width || f64::from(actual_height) != height { return Err(fail("resource format or dimensions do not match the actual bytes")); }
    }
    Ok(())
}
