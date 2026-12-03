//! Decode declared embedded containers; filenames and embedded magic scans never
//! determine an Office child's format. The caller owns the recursion budget.

use std::io::{Cursor, Read};

use cfb::CompoundFile;
use zip::ZipArchive;

use crate::document_custom_xml::{self, ContentTypes, PackageNames};

pub(crate) const MAX_CHILD_BYTES: usize = 16 * 1024 * 1024;

fn invalid(message: &str) -> String {
    format!("OFFICE_NATIVE_EMBED_INVALID: {message}")
}

fn opc_format(bytes: &[u8]) -> Result<&'static str, String> {
    let mut archive =
        ZipArchive::new(Cursor::new(bytes)).map_err(|error| invalid(&error.to_string()))?;
    let names = PackageNames::read(&mut archive)?;
    let main = document_custom_xml::main_part(&mut archive, &names)?;
    let types = ContentTypes::read(&mut archive, &names)?;
    let kind = types.for_part(&main)?;
    if kind == "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
        || kind == "application/vnd.ms-word.document.macroEnabled.main+xml"
    {
        Ok("docx")
    } else if kind == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
        || kind == "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
    {
        Ok("xlsx")
    } else {
        Err(invalid(
            "the declared main OPC part is not a supported Office child",
        ))
    }
}

fn u16_at(bytes: &[u8], offset: &mut usize) -> Result<u16, String> {
    let value = bytes
        .get(*offset..*offset + 2)
        .ok_or_else(|| invalid("truncated Ole10Native header"))?;
    *offset += 2;
    Ok(u16::from_le_bytes([value[0], value[1]]))
}

fn u32_at(bytes: &[u8], offset: &mut usize) -> Result<u32, String> {
    let value = bytes
        .get(*offset..*offset + 4)
        .ok_or_else(|| invalid("truncated Ole10Native header"))?;
    *offset += 4;
    Ok(u32::from_le_bytes([value[0], value[1], value[2], value[3]]))
}

fn string_at(bytes: &[u8], offset: &mut usize) -> Result<String, String> {
    let remaining = bytes
        .get(*offset..)
        .ok_or_else(|| invalid("invalid Ole10Native string boundary"))?;
    let end = remaining
        .iter()
        .take(4097)
        .position(|byte| *byte == 0)
        .ok_or_else(|| invalid("Ole10Native strings must terminate within 4096 bytes"))?;
    let raw = &remaining[..end];
    *offset += end + 1;
    if let Ok(value) = std::str::from_utf8(raw) {
        return Ok(value.into());
    }
    const WINDOWS_1252: [char; 32] = [
        '€', '\u{81}', '‚', 'ƒ', '„', '…', '†', '‡', 'ˆ', '‰', 'Š', '‹', 'Œ', '\u{8d}', 'Ž',
        '\u{8f}', '\u{90}', '‘', '’', '“', '”', '•', '–', '—', '˜', '™', 'š', '›', 'œ', '\u{9d}',
        'ž', 'Ÿ',
    ];
    Ok(raw
        .iter()
        .map(|byte| {
            if (0x80..=0x9f).contains(byte) {
                WINDOWS_1252[usize::from(*byte - 0x80)]
            } else {
                char::from(*byte)
            }
        })
        .collect())
}

struct NativeRecord<'a> {
    bytes: &'a [u8],
    name: String,
}

/// The OLE Package native record stores three terminated ANSI strings and a
/// length-prefixed payload. The complete source stream remains in its OPC part.
#[cfg(test)]
fn native_payload(bytes: &[u8]) -> Result<&[u8], String> {
    Ok(native_record(bytes)?.bytes)
}

fn native_record(bytes: &[u8]) -> Result<NativeRecord<'_>, String> {
    let mut offset = 0;
    let declared = u32_at(bytes, &mut offset)? as usize;
    let limit = declared
        .checked_add(4)
        .filter(|end| *end <= bytes.len())
        .ok_or_else(|| invalid("Ole10Native size exceeds the containing stream"))?;
    let record = &bytes[..limit];
    if u16_at(record, &mut offset)? != 2 {
        return Err(invalid("unsupported Ole10Native record flags"));
    }
    let label = string_at(record, &mut offset)?;
    let file = string_at(record, &mut offset)?;
    u16_at(record, &mut offset)?;
    u16_at(record, &mut offset)?;
    string_at(record, &mut offset)?;
    let size = u32_at(record, &mut offset)? as usize;
    if size == 0 || size > MAX_CHILD_BYTES {
        return Err(invalid("Ole10Native payload exceeds the child byte budget"));
    }
    let end = offset
        .checked_add(size)
        .ok_or_else(|| invalid("Ole10Native payload size overflow"))?;
    let bytes = record
        .get(offset..end)
        .ok_or_else(|| invalid("truncated Ole10Native payload"))?;
    let name = file
        .rsplit(['/', '\\'])
        .find(|name| !name.is_empty())
        .unwrap_or(&label)
        .to_owned();
    Ok(NativeRecord { bytes, name })
}

fn stream(compound: &mut CompoundFile<Cursor<&[u8]>>, name: &str) -> Result<Vec<u8>, String> {
    let input = compound
        .open_stream(name)
        .map_err(|error| invalid(&error.to_string()))?;
    let mut result = Vec::new();
    input
        .take(MAX_CHILD_BYTES as u64 + 1)
        .read_to_end(&mut result)
        .map_err(|error| invalid(&error.to_string()))?;
    if result.len() > MAX_CHILD_BYTES {
        return Err(invalid("embedded CFB stream exceeds the child byte budget"));
    }
    Ok(result)
}

pub(crate) struct AttachmentInput {
    pub bytes: Vec<u8>,
    pub name: String,
    pub mime_type: String,
    pub office_format: Option<&'static str>,
}

fn attachment_container(
    bytes: &[u8],
    name: &str,
    mime: &str,
    depth: usize,
) -> Result<AttachmentInput, String> {
    if depth >= 4 || bytes.is_empty() || bytes.len() > MAX_CHILD_BYTES {
        return Err(invalid(
            "attachment exceeds the declared container or byte budget",
        ));
    }
    if bytes.starts_with(&[0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]) {
        let mut compound =
            CompoundFile::open(Cursor::new(bytes)).map_err(|error| invalid(&error.to_string()))?;
        let mut streams = std::collections::BTreeMap::new();
        for (index, entry) in compound.walk().enumerate() {
            if index >= 2048 {
                return Err(invalid("attachment CFB directory exceeds its entry budget"));
            }
            if entry.is_stream() {
                streams.insert(
                    entry.path().to_string_lossy().to_ascii_lowercase(),
                    entry.path().to_string_lossy().into_owned(),
                );
            }
        }
        let word = streams.contains_key("/worddocument");
        let excel = streams.contains_key("/workbook") || streams.contains_key("/book");
        if word && excel {
            return Err(invalid("attachment declares ambiguous Office streams"));
        }
        if word || excel {
            return Ok(AttachmentInput {
                bytes: bytes.to_vec(),
                name: name.into(),
                mime_type: if word {
                    "application/msword"
                } else {
                    "application/vnd.ms-excel"
                }
                .into(),
                office_format: Some(if word { "doc" } else { "xls" }),
            });
        }
        if let Some(stream_name) = streams.get("/package") {
            let payload = stream(&mut compound, stream_name)?;
            return attachment_container(&payload, name, mime, depth + 1);
        }
        if let Some(stream_name) = streams.get("/\u{0001}ole10native") {
            let record = stream(&mut compound, stream_name)?;
            let payload = native_record(&record)?;
            return attachment_container(payload.bytes, &payload.name, mime, depth + 1);
        }
    }
    let office_format = if bytes.starts_with(b"PK\x03\x04") {
        opc_format(bytes).ok()
    } else {
        None
    };
    let mime = match office_format {
        Some("docx") => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        Some("xlsx") => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        _ if bytes.starts_with(b"%PDF-") => "application/pdf",
        _ if bytes.starts_with(b"\x89PNG\r\n\x1a\n") => "image/png",
        _ if bytes.starts_with(&[0xff, 0xd8, 0xff]) => "image/jpeg",
        _ if bytes.starts_with(b"GIF87a") || bytes.starts_with(b"GIF89a") => "image/gif",
        _ if bytes.starts_with(b"BM") => "image/bmp",
        _ if bytes.starts_with(b"RIFF") && bytes.get(8..12) == Some(b"WEBP") => "image/webp",
        _ => mime,
    };
    let mut name = name
        .rsplit(['/', '\\'])
        .find(|name| !name.is_empty())
        .unwrap_or("attachment.bin")
        .to_owned();
    if name.ends_with(".bin") {
        if let Some(extension) = office_format {
            name.truncate(name.len() - 3);
            name.push_str(extension);
        }
    }
    Ok(AttachmentInput {
        bytes: bytes.to_vec(),
        name,
        mime_type: mime.into(),
        office_format,
    })
}

pub(crate) fn attachment(bytes: &[u8], name: &str, mime: &str) -> Result<AttachmentInput, String> {
    attachment_container(bytes, name, mime, 0)
}

pub(crate) fn attachment_metadata(input: &AttachmentInput) -> serde_json::Value {
    use sha2::{Digest, Sha256};
    let hash = Sha256::digest(&input.bytes)
        .iter()
        .map(|byte| format!("{byte:02x}"))
        .collect::<String>();
    serde_json::json!({"name":input.name,"mimeType":input.mime_type,"size":input.bytes.len(),"sha256":hash,
        "dataBase64":office_io_common::document_custom_xml::encode_resource(&input.bytes)})
}

#[cfg(test)]
mod tests {
    use super::{attachment, native_payload};

    #[test]
    fn native_payload_checks_structured_lengths_instead_of_scanning_for_zip_magic() {
        let mut body = 2u16.to_le_bytes().to_vec();
        body.extend(b"Label\0file.xlsx\0");
        body.extend([0, 0, 0, 0]);
        body.extend(b"C:\\file.xlsx\0");
        body.extend(4u32.to_le_bytes());
        body.extend(b"DATA");
        let mut bytes = (body.len() as u32).to_le_bytes().to_vec();
        bytes.extend(body);
        assert_eq!(
            native_payload(&bytes).expect("structured native record must decode"),
            b"DATA"
        );
        bytes[0] = 0xff;
        assert!(
            native_payload(&bytes).is_err(),
            "declared size beyond the stream must be rejected"
        );
        let generic = attachment(
            b"prefixPK\x03\x04fake",
            "data.bin",
            "application/octet-stream",
        )
        .expect("arbitrary generic attachment bytes remain readable");
        assert_eq!(
            generic.office_format, None,
            "embedded ZIP magic must not change a generic attachment into an Office child"
        );
    }
}
