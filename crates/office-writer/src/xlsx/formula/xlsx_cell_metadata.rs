//! Preserve and remap native cell/value metadata in the existing XLSX package.

use std::collections::BTreeMap;

use office_io_common::conditional_format_xml::{self as xml, Element};
use office_io_common::document_drawing_package::Package as NativePackage;
use office_io_common::dynamic_array_metadata::DynamicArrayProperties;
use office_io_common::document_custom_xml as opc;
use office_io_common::native_cell_metadata::{CellMetadataBinding, CellMetadataCatalog, MetadataPart};
use serde_json::{Value, json};

use super::{CellInput, WorkbookInput, cell_from_entry};
use crate::ExportError;
use crate::opc::Package;

pub(super) fn binding(cell: &CellInput) -> Result<Option<CellMetadataBinding>, ExportError> {
    cell.metadata.as_ref().and_then(|metadata| metadata.get("nativeCellMetadata"))
        .filter(|value| !value.is_null()).map(|value| serde_json::from_value(value.clone())
            .map_err(|error| ExportError::invalid(format!("CELL_METADATA_INVALID: {error}"))))
        .transpose()
}

pub(super) fn catalog(workbook: &WorkbookInput) -> Result<Option<CellMetadataCatalog>, ExportError> {
    workbook.metadata.as_ref().and_then(|metadata| metadata.get("nativeCellMetadata"))
        .filter(|value| !value.is_null()).map(|value| serde_json::from_value(value.clone())
            .map_err(|error| ExportError::invalid(format!("CELL_METADATA_INVALID: {error}"))))
        .transpose()
}

/// An unclassified array can keep its real f/ref/cm only with a present, bounded source record.
pub(super) fn preserve_unresolved(cell: &CellInput, source: &Value, part: &MetadataPart) -> Result<(), ExportError> {
    let binding = binding(cell)?.ok_or_else(|| ExportError::unsupported(
        "ARRAY_FORMULA_UNMAPPED: unclassified array has no retained cell metadata source"))?;
    let (index, _) = part.indexes(&binding).map_err(ExportError::invalid)?;
    if index.is_none() || source.get("cellMetadataIndex").and_then(Value::as_u64)
        != binding.cell_index.map(u64::from) {
        return Err(ExportError::invalid("ARRAY_FORMULA_UNMAPPED: array source does not own the retained metadata record"));
    }
    Ok(())
}

fn materialize(source: &NativePackage, owner: &str, root: &mut Element,
    index: usize, package: &mut Package, workbook: bool) -> Result<(), ExportError> {
    let prefix = format!("xl/cellMetadataResources/{index}/{}", if workbook { "workbook" } else { "cell" });
    let source = normalized_resources(source)?;
    package.materialize_drawing_dependencies(owner, root, &source, &prefix,
        &format!("rIdCellMetadata{index}{}", if workbook { "Workbook" } else { "Cell" }))?;
    Ok(())
}

fn original_resource_name(name: &str) -> Result<String, ExportError> {
    let name = opc::canonical_part_name(name).map_err(ExportError::invalid)?;
    let mut remaining = name.as_str();
    // Earlier output paths may contain several project-owned prefixes. Flatten
    // those prefixes before assigning this save's namespace; never grow paths.
    while let Some(tail) = remaining.strip_prefix("xl/cellMetadataResources/") {
        let Some((index, tail)) = tail.split_once('/') else { break };
        let Some((owner, target)) = tail.split_once('/') else { break };
        if index.parse::<usize>().is_err() || !matches!(owner, "cell" | "workbook") {
            break;
        }
        remaining = target;
    }
    opc::canonical_part_name(remaining).map_err(ExportError::invalid)
}

fn normalized_resources(source: &NativePackage) -> Result<NativePackage, ExportError> {
    source.validate().map_err(ExportError::invalid)?;
    let mut names = BTreeMap::new();
    let mut used = std::collections::BTreeSet::new();
    for part in &source.parts {
        let next = original_resource_name(&part.part_name)?;
        let key = opc::part_name_key(&next).map_err(ExportError::invalid)?;
        if !used.insert(key) {
            return Err(ExportError::invalid("CELL_METADATA_INVALID: flattened dependency names collide"));
        }
        names.insert(opc::part_name_key(&part.part_name).map_err(ExportError::invalid)?, next);
    }
    let rewrite = |owner: &str, edges: &mut [office_io_common::document_drawing_package::Relationship]| -> Result<(), ExportError> {
        for edge in edges {
            if edge.external { continue; }
            let target = opc::resolve_target(owner, &edge.target).map_err(ExportError::invalid)?;
            let key = opc::part_name_key(&target).map_err(ExportError::invalid)?;
            let next = names.get(&key).ok_or_else(|| ExportError::invalid("CELL_METADATA_INVALID: dependency target is absent"))?;
            edge.target = format!("/{next}");
        }
        Ok(())
    };
    let mut normalized = source.clone();
    rewrite(&source.owner_part, &mut normalized.relationships)?;
    for part in &mut normalized.parts {
        let old = part.part_name.clone();
        rewrite(&old, &mut part.relationships)?;
        part.part_name = names[&opc::part_name_key(&old).map_err(ExportError::invalid)?].clone();
    }
    normalized.validate().map_err(ExportError::invalid)?;
    Ok(normalized)
}

pub(super) fn prepare(workbook: &mut WorkbookInput, package: &mut Package) -> Result<Option<String>, ExportError> {
    let original = catalog(workbook)?;
    if let Some(original) = &original { original.validate().map_err(ExportError::invalid)?; }
    let mut prepared = BTreeMap::new();
    let mut implicit = BTreeMap::<String, String>::new();
    if let Some(catalog) = &original {
        for (index, source) in catalog.sources.iter().enumerate() {
            let mut root = xml::parse(&source.xml).map_err(ExportError::invalid)?;
            let mut changed = false;
            if let Some(own) = &source.package {
                materialize(own, "xl/metadata.xml", &mut root, index, package, false)?;
                changed = true;
            }
            if let Some(own) = &source.workbook_package {
                let fingerprint = own.fingerprint().map_err(ExportError::invalid)?;
                let mut shared = true;
                for edge in &own.relationships {
                    if let Some(previous) = implicit.get(&edge.kind) {
                        if previous != &fingerprint { return Err(ExportError::unsupported(
                            "CELL_METADATA_UNMAPPED: independent native rich-value/connection tables require a shared record adapter")); }
                    } else { implicit.insert(edge.kind.clone(), fingerprint.clone()); shared = false; }
                }
                if !shared { materialize(own, "xl/workbook.xml", &mut root, index, package, true)?; }
                changed = true;
            }
            if changed {
                prepared.insert(source.id.clone(), root.render());
            }
        }
    }
    let mut part = MetadataPart::with_sources(original.as_ref(), |source| Ok(prepared.remove(&source.id)))
        .map_err(ExportError::invalid)?;
    let mut has_dynamic = false;
    for sheet in &mut workbook.sheets {
        for (key, value) in &mut sheet.cells {
            let Some(cell) = cell_from_entry(key, value) else { continue };
            let imported = binding(&cell)?;
            let (original_index, value_index) = if let Some(binding) = imported {
                part.indexes(&binding).map_err(ExportError::invalid)?
            } else { (None, None) };
            let marker = cell.metadata.as_ref().and_then(|metadata| metadata.get("nativeFormula"));
            let dynamic = marker.filter(|marker| marker.get("type").and_then(Value::as_str) == Some("array")
                && marker.get("formula").and_then(Value::as_str) == cell.formula.as_deref())
                .and_then(|marker| marker.get("dynamic")).map(|properties| {
                    properties.get("collapsed").and_then(Value::as_bool).map(DynamicArrayProperties::new)
                        .ok_or_else(|| ExportError::invalid("CELL_METADATA_INVALID: invalid dynamic array properties"))
                }).transpose()?;
            has_dynamic |= dynamic.is_some();
            if original_index.is_none() && value_index.is_none() && dynamic.is_none() { continue; }
            let cell_index = part.cell_index(original_index, dynamic).map_err(ExportError::invalid)?;
            let root = value.as_object_mut().ok_or_else(|| ExportError::invalid("CELL_METADATA_INVALID: cell must be an object"))?;
            let metadata = root.entry("metadata").or_insert_with(|| json!({})).as_object_mut()
                .ok_or_else(|| ExportError::invalid("CELL_METADATA_INVALID: cell metadata must be an object"))?;
            metadata.insert("officeCellMetadataOutput".into(), json!({ "cellIndex": cell_index, "valueIndex": value_index }));
        }
    }
    if original.is_some() || has_dynamic { part.to_xml().map(Some).map_err(ExportError::invalid) }
    else { Ok(None) }
}

pub(super) fn indexes(cell: &CellInput) -> (Option<u32>, Option<u32>) {
    let marker = cell.metadata.as_ref().and_then(|metadata| metadata.get("officeCellMetadataOutput"));
    let index = |name| marker.and_then(|marker| marker.get(name)).and_then(Value::as_u64)
        .and_then(|index| u32::try_from(index).ok()).filter(|&index| index > 0);
    (index("cellIndex"), index("valueIndex"))
}
