//! Project implicit workbook rich-value tables and explicit OPC resource closures.
//! Source: ONLYOFFICE core 17bd0351dd, RichData/RdRichData.cpp, plus MS-XLSX
//! CT_RichValueData/CT_RichValue/CT_Key and the 2022 rich-value relationship part.

use std::collections::{BTreeMap, BTreeSet};

use crate::conditional_format_xml::{self as xml, Element};
use crate::document_custom_xml as opc;
use crate::document_drawing_package::{self as native, Package, Part, Relationship};

use super::projection_tables::{self as tables, index, unmapped};
use super::source::main;

const RICH: &str = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";
const RICH_TYPES: &str = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2";
const RICH_RELS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel";
const DYNAMIC: &str = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";

pub(super) fn future_references(node: &Element, kind: &str, rich: &mut BTreeSet<u32>)
    -> Result<(), String> {
    if ["futureMetadata", "bk", "extLst", "ext"].iter().any(|name| main(node, name)) {
        for child in &node.children { future_references(child, kind, rich)?; }
    } else if kind == "XLDAPR" && node.is(DYNAMIC, "dynamicArrayProperties")
        && node.children.is_empty() {
        // fDynamic/fCollapsed are flags, with no reference to an unrelated table.
    } else if kind == "XLRICHVALUE" && node.is(RICH, "rvb") && node.children.is_empty() {
        rich.insert(index(node, "i")?);
    } else { return Err(unmapped("an opaque future extension needs its source scope")); }
    Ok(())
}

pub(super) fn remap_rich_values(node: &mut Element, mapping: &BTreeMap<u32, u32>)
    -> Result<(), String> {
    if node.is(RICH, "rvb") { tables::remap(node, "i", mapping)?; }
    for child in &mut node.children { remap_rich_values(child, mapping)?; }
    Ok(())
}

fn loaded<'source>(source: &'source Package, kind: &str)
    -> Result<Option<(&'source Relationship, &'source Part, Element)>, String> {
    let mut candidates = source.relationships.iter().filter(|edge|
        edge.kind.rsplit('/').next().is_some_and(|value| value.eq_ignore_ascii_case(kind)));
    let Some(edge) = candidates.next() else { return Ok(None) };
    if edge.external || candidates.next().is_some() { return Err(unmapped("ambiguous implicit workbook relationships")); }
    let path = opc::resolve_target(&source.owner_part, &edge.target)?;
    let part = source.parts.iter().find(|part| part.part_name.eq_ignore_ascii_case(&path))
        .ok_or("CELL_METADATA_INVALID: implicit workbook resource is absent")?;
    let bytes = native::decode(&part.data_base64)?;
    let text = std::str::from_utf8(&bytes).map_err(|_| "CELL_METADATA_INVALID: workbook resource is not UTF-8 XML")?;
    Ok(Some((edge, part, xml::parse(text)?)))
}

fn selected_structure<'source>(structures: &'source Element, record: &Element)
    -> Result<&'source Element, String> {
    structures.children.iter().filter(|node| node.is(RICH, "s")).nth(index(record, "s")? as usize)
        .ok_or("CELL_METADATA_INVALID: rich-value structure index is outside its source".into())
}

fn rich_fields<'source>(record: &'source Element, structure: &'source Element)
    -> Result<Vec<(&'source Element, &'source Element)>, String> {
    if record.children.iter().any(|node| !node.is(RICH, "v") && !node.is(RICH, "fb"))
        || structure.children.iter().any(|node| !node.is(RICH, "k")) {
        return Err(unmapped("an opaque rich-value field requires its original scope"));
    }
    let values = record.children.iter().filter(|node| node.is(RICH, "v")).collect::<Vec<_>>();
    if values.len() != structure.children.len() {
        return Err("CELL_METADATA_INVALID: rich-value field count does not match its structure".into());
    }
    Ok(values.into_iter().zip(&structure.children).collect())
}

fn scalar_index(value: &Element) -> Result<u32, String> {
    if !value.children.is_empty() { return Err(unmapped("a rich-value index contains opaque markup")); }
    value.text.trim().parse().map_err(|_| "CELL_METADATA_INVALID: malformed rich-value dependency index".into())
}

fn project_types(source: &Element, names: &BTreeSet<String>) -> Result<Element, String> {
    if !source.is(RICH_TYPES, "rvTypesInfo") || source.children.iter()
        .any(|node| !node.is(RICH_TYPES, "global") && !node.is(RICH_TYPES, "types")) {
        return Err(unmapped("an opaque rich-value type table requires its original scope"));
    }
    let mut projected = tables::envelope(source, &[])?;
    for child in &source.children {
        let mut node = source.detached_child(child);
        if node.is(RICH_TYPES, "types") {
            if node.children.iter().any(|node| !node.is(RICH_TYPES, "type")) {
                return Err(unmapped("an opaque rich-value type list requires its original scope"));
            }
            node.replace_children(|node| !node.attribute_ns("", "name").is_some_and(|name| names.contains(name)), Vec::new());
        }
        projected.push(node);
    }
    Ok(projected)
}

/// Project transitive r references, scalar fields, local-image entries and used MDX connections.
/// Array/property-bag schemas remain in the explicit retained-source fallback.
pub(super) fn project_workbook(source: Option<&Package>, rich: &BTreeSet<u32>,
    connections: &BTreeSet<String>) -> Result<(Option<Package>, BTreeMap<u32, u32>), String> {
    if rich.is_empty() && connections.is_empty() { return Ok((None, BTreeMap::new())); }
    let Some(source) = source else {
        if !rich.is_empty() { return Err("CELL_METADATA_INVALID: rich-value data package is absent".into()); }
        return Ok((None, BTreeMap::new()));
    };
    source.validate()?;
    let mut roots = Vec::new();
    let mut replacements = BTreeMap::<String, Element>::new();
    let mut value_mapping = BTreeMap::new();
    if !rich.is_empty() {
        let (value_edge, value_part, values) = loaded(source, "rdRichValue")?
            .ok_or("CELL_METADATA_INVALID: rich-value data relationship is absent")?;
        let (structure_edge, structure_part, structures) = loaded(source, "rdRichValueStructure")?
            .ok_or("CELL_METADATA_INVALID: rich-value structure relationship is absent")?;
        if !values.is(RICH, "rvData") || !structures.is(RICH, "rvStructures") {
            return Err("CELL_METADATA_INVALID: invalid rich-value table root".into());
        }
        let mut selected_values = rich.clone();
        let mut selected_structures = BTreeSet::new();
        let mut images = BTreeSet::new();
        let mut pending = rich.iter().copied().collect::<Vec<_>>();
        let mut visited = BTreeSet::new();
        while let Some(value) = pending.pop() {
            if !visited.insert(value) { continue; }
            let record = values.children.iter().filter(|node| node.is(RICH, "rv")).nth(value as usize)
                .ok_or("CELL_METADATA_INVALID: rich-value index is outside its source")?;
            let structure = selected_structure(&structures, record)?;
            selected_structures.insert(index(record, "s")?);
            for (value, key) in rich_fields(record, structure)? {
                let name = key.attribute_ns("", "n").ok_or("CELL_METADATA_INVALID: rich-value key has no name")?;
                let kind = key.attribute_ns("", "t").unwrap_or("n");
                if name == "_rvRel:LocalImageIdentifier" && kind == "i" { images.insert(scalar_index(value)?); }
                else if name.starts_with("_rvRel:") { return Err(unmapped("an unknown rich-value relationship key needs an adapter")); }
                else if kind == "r" {
                    let dependency = scalar_index(value)?;
                    if selected_values.insert(dependency) { pending.push(dependency); }
                } else if !matches!(kind, "b" | "n" | "d" | "e" | "s" | "i") {
                    return Err(unmapped("a rich array/property-bag key needs its transitive record adapter"));
                }
            }
        }
        let (mut projected_values, mapping) = tables::select(&values, "rv", &selected_values, 0)?;
        value_mapping = mapping;
        let (projected_structures, structure_mapping) = tables::select(&structures, "s", &selected_structures, 0)?;
        let names = projected_structures.children.iter().filter_map(|node| node.attribute_ns("", "t"))
            .map(str::to_owned).collect::<BTreeSet<_>>();
        let mut image_mapping = BTreeMap::new();
        if !images.is_empty() {
            let (edge, part, rels) = loaded(source, "richValueRel")?
                .ok_or("CELL_METADATA_INVALID: local-image rich-value relationship table is absent")?;
            if !rels.is(RICH_RELS, "richValueRels") { return Err("CELL_METADATA_INVALID: invalid rich-value relationship root".into()); }
            let (projected, mapping) = tables::select(&rels, "rel", &images, 0)?;
            image_mapping = mapping;
            roots.push(edge.clone()); replacements.insert(part.part_name.clone(), projected);
        }
        for record in &mut projected_values.children {
            let structure = selected_structure(&structures, record)?;
            let keys = structure.children.iter().collect::<Vec<_>>();
            for (value, key) in record.children.iter_mut().filter(|node| node.is(RICH, "v")).zip(keys) {
                let mapping = if key.attribute_ns("", "t") == Some("r") { Some(&value_mapping) }
                    else if key.attribute_ns("", "n") == Some("_rvRel:LocalImageIdentifier") { Some(&image_mapping) }
                    else { None };
                if let Some(mapping) = mapping {
                    let next = mapping.get(&scalar_index(value)?).ok_or("CELL_METADATA_INVALID: projected rich dependency is absent")?;
                    value.set_text(next.to_string());
                }
            }
            tables::remap(record, "s", &structure_mapping)?;
        }
        roots.extend([value_edge.clone(), structure_edge.clone()]);
        replacements.insert(value_part.part_name.clone(), projected_values);
        replacements.insert(structure_part.part_name.clone(), projected_structures);
        if let Some((edge, part, root)) = loaded(source, "rdRichValueTypes")? {
            roots.push(edge.clone()); replacements.insert(part.part_name.clone(), project_types(&root, &names)?);
        }
    }
    if !connections.is_empty() {
        if let Some((edge, part, root)) = loaded(source, "connections")? {
            if !main(&root, "connections") || root.children.iter().any(|node| !main(node, "connection")) {
                return Err(unmapped("an opaque connection table requires its original source scope"));
            }
            let mut projected = tables::envelope(&root, &[])?;
            for connection in &root.children {
                if connection.attribute_ns("", "name").is_some_and(|name| connections.contains(name)) {
                    projected.push(root.detached_child(connection));
                }
            }
            roots.push(edge.clone()); replacements.insert(part.part_name.clone(), projected);
        }
    }
    let projected = native::capture_relationships(&source.owner_part, roots, |name| {
        let part = source.parts.iter().find(|part| part.part_name.eq_ignore_ascii_case(name))
            .ok_or("CELL_METADATA_INVALID: projected resource closure is incomplete")?;
        if let Some(root) = replacements.get(&part.part_name) {
            root.validate_fragment()?;
            let refs = native::references(root);
            let relationships = part.relationships.iter().filter(|edge| refs.contains(&edge.id)).cloned().collect();
            Ok((part.content_type.clone(), root.render().into_bytes(), relationships))
        } else {
            Ok((part.content_type.clone(), native::decode(&part.data_base64)?, part.relationships.clone()))
        }
    })?;
    Ok(((!projected.relationships.is_empty()).then_some(projected), value_mapping))
}
