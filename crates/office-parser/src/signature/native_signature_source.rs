//! Discover the real OPC signature origin graph during Office import.
//!
//! ONLYOFFICE OOXMLVerifier.cpp, commit
//! 17bd0351dd86be42e98382086938e18969a4e7ab. This is source discovery, not
//! cryptographic verification. The original package stays owned by the Worker.

use std::collections::BTreeMap;
use std::io::{Cursor, Read};

use office_io_common::opc_signature_parts;
use office_io_common::opc_signature_parts::ContentTypes;
use serde::Serialize;
use zip::ZipArchive;

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct NativeSignatureInfo {
    pub version: u8,
    pub part_names: Vec<String>,
    pub graph_errors: Vec<String>,
}

fn read_part(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    name: &str,
    remaining: &mut usize,
) -> Result<Vec<u8>, String> {
    let mut entry = archive
        .by_name(name)
        .map_err(|error| format!("SIGNATURE_INVALID_PACKAGE: {error}"))?;
    let size = usize::try_from(entry.size())
        .map_err(|_| "SIGNATURE_MEMORY_LIMIT: metadata part is too large")?;
    if size > *remaining {
        return Err("SIGNATURE_MEMORY_LIMIT: signature graph metadata exceeds its budget".into());
    }
    *remaining -= size;
    let mut bytes = Vec::new();
    bytes
        .try_reserve_exact(size)
        .map_err(|error| format!("SIGNATURE_MEMORY_LIMIT: {error}"))?;
    entry
        .take(size as u64 + 1)
        .read_to_end(&mut bytes)
        .map_err(|error| format!("SIGNATURE_INVALID_PACKAGE: {error}"))?;
    if bytes.len() != size {
        return Err("SIGNATURE_INVALID_PACKAGE: graph metadata size mismatch".into());
    }
    Ok(bytes)
}

pub fn read(bytes: &[u8], format: &str) -> Result<Option<NativeSignatureInfo>, String> {
    if !matches!(format, "docx" | "xlsx" | "xlsb") {
        return Ok(None);
    }
    let mut archive = ZipArchive::new(Cursor::new(bytes))
        .map_err(|error| format!("SIGNATURE_INVALID_PACKAGE: {error}"))?;
    if archive.len() > opc_signature_parts::MAXIMUM_REFERENCES {
        return Err("SIGNATURE_MEMORY_LIMIT: package part count exceeds its budget".into());
    }
    let mut parts = BTreeMap::new();
    for index in 0..archive.len() {
        let entry = archive
            .by_index(index)
            .map_err(|error| format!("SIGNATURE_INVALID_PACKAGE: {error}"))?;
        if entry.is_dir() {
            continue;
        }
        let name = entry
            .name()
            .map_err(|error| format!("SIGNATURE_INVALID_PACKAGE: {error}"))?
            .into_owned();
        opc_signature_parts::validate_part_name(&name)?;
        if parts.insert(name, Vec::new()).is_some() {
            return Err("SIGNATURE_INVALID_PACKAGE: duplicate package part".into());
        }
    }
    let mut remaining = 16 * 1024 * 1024;
    let content_bytes = read_part(&mut archive, "[Content_Types].xml", &mut remaining)?;
    let content = ContentTypes::parse(
        std::str::from_utf8(&content_bytes)
            .map_err(|error| format!("SIGNATURE_INVALID_PACKAGE: {error}"))?,
    )?;
    parts.insert("[Content_Types].xml".into(), content_bytes);
    let root = if parts.contains_key("_rels/.rels") {
        let bytes = read_part(&mut archive, "_rels/.rels", &mut remaining)?;
        let entries = opc_signature_parts::relationships(
            std::str::from_utf8(&bytes)
                .map_err(|error| format!("SIGNATURE_INVALID_PACKAGE: {error}"))?,
        )?;
        parts.insert("_rels/.rels".into(), bytes);
        entries
    } else {
        Vec::new()
    };
    let has_typed_source = content
        .overrides
        .values()
        .chain(content.defaults.values())
        .any(|kind| {
            matches!(
                kind.as_str(),
                opc_signature_parts::SIGNATURE_CONTENT_TYPE
                    | opc_signature_parts::ORIGIN_CONTENT_TYPE
            )
        });
    let origins: Vec<_> = root
        .iter()
        .filter(|entry| entry.kind == opc_signature_parts::ORIGIN_RELATIONSHIP)
        .collect();
    if !has_typed_source && origins.is_empty() {
        return Ok(None);
    }
    for origin in origins {
        if origin.external {
            continue;
        }
        // Discovery records malformed signature links below. Keep the source
        // available so users can inspect or remove an invalid origin graph.
        let Ok(name) = opc_signature_parts::resolve_relationship_target("", &origin.target) else {
            continue;
        };
        let rels = opc_signature_parts::relationships_part(&name)?;
        if parts.contains_key(&rels) {
            let bytes = read_part(&mut archive, &rels, &mut remaining)?;
            parts.insert(rels, bytes);
        }
    }
    let (part_names, graph_errors) = opc_signature_parts::signature_parts(&parts, &content)?;
    Ok(Some(NativeSignatureInfo {
        version: 1,
        part_names,
        graph_errors,
    }))
}
