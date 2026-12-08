//! Resolve authored SDT properties through the current OPC relationships.
use std::collections::{BTreeMap, HashMap};
use std::io::Cursor;

use office_io_common::chart_xml;
use office_io_common::document_content_controls::{self as contract, ControlSourceEntry};
use office_io_common::document_custom_xml as opc;
use zip::ZipArchive;

use crate::document_custom_xml::{self as package, PackageNames};

pub(super) fn read(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
) -> Result<HashMap<String, ControlSourceEntry>, String> {
    let names = PackageNames::read(archive)?;
    let main = package::main_part(archive, &names)?;
    let mut candidates = BTreeMap::from([(
        opc::part_name_key(contract::CONTROL_SOURCE_PART)?,
        contract::CONTROL_SOURCE_PART.to_owned(),
    )]);
    if let Some((_, relationships)) = package::related(archive, &names, &main)? {
        for relationship in relationships {
            if !opc::relationship_is(&relationship.kind, "customXml") {
                continue;
            }
            if relationship.external {
                return Err(
                    "DOCX_SDT_SOURCE_INVALID: external authored properties are not fetched".into(),
                );
            }
            let target = opc::resolve_target(&main, &relationship.target)?;
            candidates
                .entry(opc::part_name_key(&target)?)
                .or_insert(target);
        }
    }
    if candidates.len() > opc::MAX_PARTS + 1 {
        return Err("DOCX_SDT_RESOURCE_LIMIT: too many related source candidates".into());
    }
    let mut total = 0usize;
    let mut result = None;
    for part in candidates.into_values() {
        let Some(bytes) = package::bytes(
            archive,
            &names,
            &part,
            office_io_common::document_watermark_package_proof::MAX_XML_BYTES,
        )?
        else {
            continue;
        };
        total = total
            .checked_add(bytes.len())
            .filter(|size| *size <= opc::MAX_TOTAL_BYTES)
            .ok_or("DOCX_SDT_RESOURCE_LIMIT: related source classification exceeds 64 MiB")?;
        let (xml, _, _) = opc::decode_xml_text(
            &bytes,
            office_io_common::document_watermark_package_proof::MAX_XML_BYTES,
        )?;
        let (root, namespace) = opc::xml_root_identity(&xml)?;
        if root != "controls" || namespace.as_deref() != Some(contract::CONTROL_SOURCE_NAMESPACE) {
            continue;
        }
        if result.is_some() {
            return Err("DOCX_SDT_SOURCE_INVALID: more than one authored property source".into());
        }
        if bytes.len().max(xml.len()) > contract::MAX_CONTROL_SOURCE_BYTES {
            return Err(
                "DOCX_SDT_RESOURCE_LIMIT: authored control properties exceed 16 MiB".into(),
            );
        }
        let root = chart_xml::parse(&xml)?;
        if root.attrs.get("version").map(String::as_str) != Some("1") {
            return Err("Native SDT source mapping has an invalid version".into());
        }
        let mut entries = Vec::new();
        for node in &root.children {
            if node.name != "control"
                || node.namespace != root.namespace
                || !node.children.is_empty()
            {
                return Err("Native SDT source mapping has an unknown entry".into());
            }
            entries.push(
                serde_json::from_str::<ControlSourceEntry>(&node.text)
                    .map_err(|error| error.to_string())?,
            );
        }
        contract::validate_source_entries(&entries)?;
        result = Some(
            entries
                .into_iter()
                .map(|entry| (entry.native_id.clone(), entry))
                .collect(),
        );
    }
    Ok(result.unwrap_or_default())
}
