//! Restore native mailMerge XML and remap its real OPC relationships.

use std::collections::BTreeMap;

use office_io_common::document_custom_xml as opc;
use office_io_common::document_drawing_package::Package as DependencyPackage;
use office_io_common::document_mail_merge::DocumentMailMergeConnection;
use serde::Deserialize;
use serde_json::Value;

use crate::ExportError;
use crate::opc::Package;

fn stabilize_names(package: &mut DependencyPackage) -> Result<(), ExportError> {
    let mut names = BTreeMap::new();
    for (index, part) in package.parts.iter().enumerate() {
        let extension = part.part_name.rsplit('.').next().unwrap_or("bin");
        let extension =
            if extension.len() <= 16 && extension.chars().all(|c| c.is_ascii_alphanumeric()) {
                extension
            } else {
                "bin"
            };
        names.insert(
            opc::part_name_key(&part.part_name).map_err(ExportError::invalid)?,
            format!("parts/item{index}.{extension}"),
        );
    }
    let target = |owner: &str, old: &str| -> Result<String, ExportError> {
        let resolved = opc::resolve_target(owner, old).map_err(ExportError::invalid)?;
        let key = opc::part_name_key(&resolved).map_err(ExportError::invalid)?;
        names
            .get(&key)
            .map(|name| format!("/{name}"))
            .ok_or_else(|| {
                ExportError::invalid("DOCX_MAIL_MERGE_INVALID: missing dependency target")
            })
    };
    for relation in &mut package.relationships {
        if !relation.external {
            relation.target = target(&package.owner_part, &relation.target)?;
        }
    }
    for part in &mut package.parts {
        for relation in &mut part.relationships {
            if !relation.external {
                relation.target = target(&part.part_name, &relation.target)?;
            }
        }
        let key = opc::part_name_key(&part.part_name).map_err(ExportError::invalid)?;
        part.part_name = names[&key].clone();
    }
    package.owner_part = "settings.xml".into();
    Ok(())
}

pub(super) fn settings(model: &Value, package: &mut Package) -> Result<String, ExportError> {
    let Some(value) = model
        .get("metadata")
        .and_then(|metadata| metadata.get("documentMailMergeConnection"))
    else {
        return Ok(String::new());
    };
    let mut connection = DocumentMailMergeConnection::deserialize(value)
        .map_err(|error| ExportError::invalid(format!("DOCX_MAIL_MERGE_INVALID: {error}")))?;
    let mut node = connection.element().map_err(ExportError::invalid)?;
    stabilize_names(&mut connection.package)?;
    package.materialize_drawing_dependencies(
        "word/settings.xml",
        &mut node,
        &connection.package,
        "word/office-mail-merge",
        "rIdMailMerge",
    )?;
    Ok(node.render())
}
