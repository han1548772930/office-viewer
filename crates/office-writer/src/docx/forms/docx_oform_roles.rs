//! Write the native OFORM parts beside the generated Word document. Inner
//! part bytes and their relationship IDs stay intact; only document-owned SDT
//! IDs are moved away from the generated document relationships.

use std::collections::BTreeMap;

use office_io_common::{document_custom_xml as opc, document_drawing_package as native};
use serde::Deserialize;
use serde_json::Value;

use super::{get, preserved_root, source_xml};
use crate::{ExportError, opc::Package};

const DOCUMENT: &str = "word/document.xml";
const MAIN: &str = "https://schemas.onlyoffice.com/relationships/oform-main";
const FIELD: &str = "https://schemas.onlyoffice.com/relationships/oform-fieldMaster";

fn new_id(index: usize) -> String {
    format!("rIdOfficeStudioOform{}", index + 1)
}

fn rewrite_fields(root: &mut source_xml::Element, ids: &mut BTreeMap<String, String>) -> bool {
    fn field(node: &mut source_xml::Element, ids: &mut BTreeMap<String, String>) -> bool {
        for attribute in &mut node.attributes {
            if attribute.local == "id"
                && matches!(
                    attribute.namespace.as_str(),
                    native::REL_NS | native::STRICT_REL_NS
                )
            {
                // A dangling original SDT cannot acquire a new binding just
                // because generated settings/styles happen to use its old r:id.
                let new = new_id(ids.len());
                attribute.value = ids
                    .entry(std::mem::take(&mut attribute.value))
                    .or_insert(new)
                    .clone();
            }
        }
        true
    }
    let mut changed = false;
    for item in &mut root.content {
        let source_xml::Content::Element(node) = item else {
            continue;
        };
        if node.is_word("oform") {
            changed |= field(node, ids);
        }
        if node.is_word("formPr") {
            for item in &mut node.content {
                if let source_xml::Content::Element(node) = item
                    && node.is_word("field")
                {
                    changed |= field(node, ids);
                }
            }
        }
    }
    changed
}

pub(super) fn prepare(package: &mut Package, model: &mut Value) -> Result<(), ExportError> {
    let source = get(get(get(model, "metadata"), "source"), "nativeOformSource");
    let mut ids = BTreeMap::new();
    if !source.is_null() {
        if get(source, "version").as_u64() != Some(1)
            || get(source, "unavailable").as_bool() == Some(true)
        {
            return Err(ExportError::invalid(
                "DOCX_OFORM_UNMAPPED: native OFORM package relationships cannot be safely rewritten",
            ));
        }
        let retained = native::Package::deserialize(get(source, "package"))
            .map_err(|error| ExportError::invalid(error.to_string()))?;
        retained.validate().map_err(ExportError::invalid)?;
        for part in &retained.parts {
            if !opc::part_name_key(&part.part_name)
                .map_err(ExportError::invalid)?
                .starts_with("oform/")
            {
                return Err(ExportError::invalid(
                    "DOCX OFORM part is outside its package directory",
                ));
            }
            package.add_binary(
                &part.part_name,
                &part.content_type,
                native::decode(&part.data_base64).map_err(ExportError::invalid)?,
            )?;
            for link in &part.relationships {
                package.add_relationship(
                    Some(&part.part_name),
                    &link.id,
                    &link.kind,
                    &link.target,
                    link.external,
                )?;
            }
        }
        for link in &retained.relationships {
            if link.external || !matches!(link.kind.as_str(), MAIN | FIELD) {
                return Err(ExportError::invalid(
                    "DOCX OFORM document relationship has an invalid type or target",
                ));
            }
            let target = opc::resolve_target(&retained.owner_part, &link.target)
                .map_err(ExportError::invalid)?;
            let id = new_id(ids.len());
            package.add_relationship(
                Some(DOCUMENT),
                &id,
                &link.kind,
                &format!("/{target}"),
                false,
            )?;
            ids.insert(link.id.clone(), id);
        }
    }
    if let Some(controls) = model
        .get_mut("contentControls")
        .and_then(Value::as_array_mut)
    {
        for control in controls {
            if get(
                get(get(control, "metadata"), "nativeOformRole"),
                "unsupportedOwner",
            )
            .as_bool()
                == Some(true)
            {
                return Err(ExportError::invalid(
                    "DOCX_OFORM_UNMAPPED: an OFORM role relationship belongs to an auxiliary story",
                ));
            }
            let Some(raw) = control.get_mut("rawSdtPr") else {
                continue;
            };
            let Some(xml) = raw
                .as_str()
                .filter(|xml| xml.contains("oform") || xml.contains("field"))
            else {
                continue;
            };
            let mut root = preserved_root(xml, "sdtPr")?;
            if rewrite_fields(&mut root, &mut ids) {
                *raw = Value::String(root.render(None));
            }
        }
    }
    Ok(())
}
