use std::io::{Cursor, Read as _, Write as _};

use base64::{Engine as _, engine::general_purpose::STANDARD};
use cfb::CompoundFile;
use office_io_common::{
    conditional_format_xml::Element,
    document_custom_xml as opc,
    document_drawing_package::{self as native, Package},
    office_ole::{MAX_NATIVE_PAYLOAD_BYTES as MAX_BYTES, native_payload_sha256, native_record},
};
use serde::Deserialize;
use serde_json::Value;

use crate::ExportError;

const CFB_MAGIC: &[u8] = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1";
const ZIP_MAGIC: &[u8] = b"PK\x03\x04";
const OLE_CONTENT_TYPE: &str = "application/vnd.openxmlformats-officedocument.oleObject";
const PACKAGE_STREAM: &str = "/Package";
const NATIVE_STREAM: &str = "/\u{0001}Ole10Native";

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Replacement<'a> {
    relationship_id: &'a str,
    attachment_id: &'a str,
    original_sha256: &'a str,
    data_base64: &'a str,
}

fn invalid(message: impl std::fmt::Display) -> ExportError {
    ExportError::invalid(format!("Invalid embedded workbook: {message}"))
}

pub(crate) fn apply(
    source: &Value,
    object: &Element,
    package: &mut Package,
) -> Result<(), ExportError> {
    let Some(value) = source.get("workbookReplacement") else {
        return Ok(());
    };
    let replacement = Replacement::deserialize(value).map_err(invalid)?;
    if !native::references(object).contains(replacement.relationship_id) {
        return Err(invalid("replacement relationship is not owned by the OLE object"));
    }
    let link = package.relationships.iter().find(|item| item.id == replacement.relationship_id
        && !item.external && (item.kind.ends_with("/oleObject") || item.kind.ends_with("/package")))
        .ok_or_else(|| invalid("replacement relationship does not refer to a compound file"))?;
    let path = opc::resolve_target(package.owner_part.trim_start_matches('/'), &link.target).map_err(invalid)?;
    let part = package.parts.iter_mut().find(|part| part.content_type == OLE_CONTENT_TYPE
        && opc::canonical_part_name(part.part_name.trim_start_matches('/')).is_ok_and(|name| name.eq_ignore_ascii_case(&path)))
        .ok_or_else(|| invalid("compound file part is missing"))?;
    let new_payload = native::decode(replacement.data_base64).map_err(invalid)?;
    if !new_payload.starts_with(ZIP_MAGIC) || native_payload_sha256(&new_payload) != replacement.attachment_id {
        return Err(invalid("the replacement differs from the declared XLSX payload"));
    }
    let wrapper = native::decode(&part.data_base64).map_err(invalid)?;
    if !wrapper.starts_with(CFB_MAGIC) {
        return Err(invalid("invalid compound file magic"));
    }
    let bytes = replace_payload(wrapper, &new_payload, replacement.original_sha256, 0)?;
    part.data_base64 = STANDARD.encode(bytes);
    Ok(())
}

fn replace_payload(
    source: Vec<u8>,
    replacement: &[u8],
    expected_digest: &str,
    depth: usize,
) -> Result<Vec<u8>, ExportError> {
    if source.len() > MAX_BYTES || depth >= 4 {
        return Err(invalid("compound file byte or nesting budget exceeded"));
    }
    if source.starts_with(ZIP_MAGIC) && native_payload_sha256(&source) == expected_digest {
        return Ok(replacement.to_vec());
    }
    if !source.starts_with(CFB_MAGIC) {
        return Err(invalid("embedded workbook differs from the extracted original"));
    }
    let mut compound = CompoundFile::open(Cursor::new(source)).map_err(invalid)?;
    if compound.walk().take(2049).count() > 2048 {
        return Err(invalid("compound file entry budget exceeded"));
    }
    let name = if compound.is_stream(PACKAGE_STREAM) { PACKAGE_STREAM }
        else if compound.is_stream(NATIVE_STREAM) { NATIVE_STREAM }
        else { return Err(invalid("no Package or Ole10Native stream")) };
    let mut stream = compound.open_stream(name).map_err(invalid)?;
    let mut original = Vec::new();
    (&mut stream).take(MAX_BYTES as u64 + 1).read_to_end(&mut original).map_err(invalid)?;
    if original.len() > MAX_BYTES {
        return Err(invalid("compound stream exceeds the byte budget"));
    }
    let bytes = if name == NATIVE_STREAM {
        let record = native_record(&original).map_err(invalid)?;
        let content = replace_payload(record.bytes.to_vec(), replacement, expected_digest, depth + 1)?;
        let payload_end = record.payload_offset + record.bytes.len();
        let new_end = record.record_end - record.bytes.len() + content.len();
        let total = original.len() - record.bytes.len() + content.len();
        if total > MAX_BYTES {
            return Err(invalid("updated Ole10Native stream exceeds the byte budget"));
        }
        let mut bytes = Vec::with_capacity(total);
        bytes.extend_from_slice(&((new_end - 4) as u32).to_le_bytes());
        bytes.extend_from_slice(&original[4..record.payload_offset - 4]);
        bytes.extend_from_slice(&(content.len() as u32).to_le_bytes());
        bytes.extend_from_slice(&content);
        bytes.extend_from_slice(&original[payload_end..]);
        bytes
    } else {
        replace_payload(original, replacement, expected_digest, depth + 1)?
    };
    stream.set_len(0).map_err(invalid)?;
    stream.write_all(&bytes).map_err(invalid)?;
    stream.flush().map_err(invalid)?;
    drop(stream);
    compound.flush().map_err(invalid)?;
    let result = compound.into_inner().into_inner();
    if result.len() > MAX_BYTES {
        return Err(invalid("updated compound file exceeds the byte budget"));
    }
    Ok(result)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn read(compound: &mut CompoundFile<Cursor<Vec<u8>>>, name: &str) -> Vec<u8> {
        let mut bytes = Vec::new();
        compound.open_stream(name).unwrap().read_to_end(&mut bytes).unwrap();
        bytes
    }

    #[test]
    fn refresh_preserves_cfb_streams_and_ole10native_header_and_trailer() {
        let original = b"PK\x03\x04old workbook";
        let update = [ZIP_MAGIC, &vec![42; 5_120]].concat();
        let mut native_stream = vec![0; 4];
        native_stream.extend_from_slice(b"\x02\0Original\0c:\\file.xlsx\0\0\0\0\0scratch\0");
        native_stream.extend_from_slice(&(original.len() as u32).to_le_bytes());
        native_stream.extend_from_slice(original);
        native_stream.extend_from_slice(&[7, 8, 9]);
        let length = (native_stream.len() - 4) as u32;
        native_stream[..4].copy_from_slice(&length.to_le_bytes());
        native_stream.extend_from_slice(b"outside");

        for (name, bytes) in [(PACKAGE_STREAM, original.as_slice()), (NATIVE_STREAM, &native_stream)] {
            let mut wrapper = CompoundFile::create(Cursor::new(Vec::new())).unwrap();
            wrapper.create_stream(name).unwrap().write_all(bytes).unwrap();
            wrapper.create_stream("/Preview").unwrap().write_all(b"original presentation").unwrap();
            wrapper.flush().unwrap();
            let source = wrapper.into_inner().into_inner();
            assert!(replace_payload(source.clone(), &update, "wrong digest", 0).is_err());
            let output = replace_payload(source, &update, &native_payload_sha256(original), 0).unwrap();
            let mut reopened = CompoundFile::open(Cursor::new(output)).unwrap();
            assert_eq!(read(&mut reopened, "/Preview"), b"original presentation");
            let payload = read(&mut reopened, name);
            if name == PACKAGE_STREAM {
                assert_eq!(payload, update);
            } else {
                let record = native_record(&payload).unwrap();
                assert_eq!(record.name, "file.xlsx");
                assert_eq!(record.bytes, update);
                assert_eq!(&payload[record.record_end - 3..], b"\x07\x08\x09outside");
            }
        }
    }
}
