//! Merge metadata table indexes while retaining unrelated XML and namespace scopes.
//! `rc t` is one-based; future/MDX/string references are zero-based. The mappings
//! follow ONLYOFFICE core 17bd0351dd, OOXML/XlsxFormat/Workbook/Metadata.cpp.

use std::collections::BTreeMap;

use crate::conditional_format_xml::{Element, MAIN_NAMESPACE, STRICT_MAIN_NAMESPACE};

use super::source::main;

#[derive(Default)]
pub(super) struct TableMapping {
    pub cell_offset: u32,
    pub cell_count: u32,
    pub value_offset: u32,
    pub value_count: u32,
}

/// A metadata part has one SpreadsheetML dialect even when imported sources differ.
/// Extension namespaces and qualified attribute values are retained independently.
pub(super) fn normalize_main_namespace(node: &mut Element, target: &str) {
    if matches!(node.namespace.as_str(), MAIN_NAMESPACE | STRICT_MAIN_NAMESPACE) {
        node.namespace = target.to_owned();
    }
    for child in &mut node.children { normalize_main_namespace(child, target); }
}

fn count(root: &Element, name: &str, child: &str) -> Result<u32, String> {
    let count = root.children.iter().find(|node| main(node, name))
        .map_or(0, |table| table.children.iter().filter(|node| main(node, child)).count());
    u32::try_from(count).map_err(|_| "CELL_METADATA_LIMIT: metadata index exceeds u32".into())
}

pub(super) fn mapping(root: &Element) -> Result<TableMapping, String> {
    Ok(TableMapping { cell_count: count(root, "cellMetadata", "bk")?,
        value_count: count(root, "valueMetadata", "bk")?, ..Default::default() })
}

pub(super) fn table_mut<'a>(root: &'a mut Element, name: &str) -> &'a mut Element {
    let index = root.children.iter().position(|node| main(node, name)).unwrap_or_else(|| {
        root.insert_before(|node| match name {
            "metadataTypes" => true,
            "metadataStrings" => !main(node, "metadataTypes"),
            "mdxMetadata" => !main(node, "metadataTypes") && !main(node, "metadataStrings"),
            "futureMetadata" => main(node, "cellMetadata") || main(node, "valueMetadata") || main(node, "extLst"),
            "cellMetadata" => main(node, "valueMetadata") || main(node, "extLst"),
            _ => main(node, "extLst"),
        }, Element::new(&root.namespace, name));
        root.children.len() - 1
    });
    &mut root.children[index]
}

pub(super) fn update_count(table: &mut Element, child: &str) {
    table.set_attr("count", table.children.iter().filter(|node| main(node, child)).count().to_string());
}

fn append_table(root: &mut Element, source_root: &Element, name: &str, child: &str,
    mut transform: impl FnMut(&mut Element) -> Result<(), String>) -> Result<u32, String> {
    let offset = count(root, name, child)?;
    let Some(source) = source_root.children.iter().find(|node| main(node, name)) else { return Ok(offset) };
    let target = table_mut(root, name);
    for entry in &source.children {
        let mut entry = source_root.detached_child(&source.detached_child(entry));
        transform(&mut entry)?;
        target.push(entry);
    }
    if name != "mdxMetadata" { update_count(target, child); }
    Ok(offset)
}

fn add_index(node: &mut Element, name: &str, offset: u32) -> Result<(), String> {
    let Some(value) = node.attribute_ns("", name) else { return Ok(()) };
    let value = value.parse::<u32>().ok().and_then(|value| value.checked_add(offset))
        .ok_or("CELL_METADATA_INVALID: malformed or overflowing metadata index")?;
    node.set_attr(name, value.to_string());
    Ok(())
}

pub(super) fn mdx_string_attributes(node: &Element) -> &'static [&'static str] {
    if main(node, "mdx") { &["n"] }
        else if main(node, "ms") { &["ns"] }
        else if main(node, "p") || main(node, "k") { &["n", "np"] }
        else if main(node, "n") { &["x"] }
        else { &[] }
}

fn shift_mdx(node: &mut Element, strings: u32) -> Result<(), String> {
    for name in mdx_string_attributes(node) { add_index(node, name, strings)?; }
    for child in &mut node.children { shift_mdx(child, strings)?; }
    Ok(())
}

pub(super) fn append(root: &mut Element, mut source: Element) -> Result<TableMapping, String> {
    normalize_main_namespace(&mut source, &root.namespace);
    let original = mapping(&source)?;
    let mut types = BTreeMap::new();
    if let Some(source_types) = source.children.iter().find(|node| main(node, "metadataTypes")) {
        let target = table_mut(root, "metadataTypes");
        for (index, source_type) in source_types.children.iter().filter(|node| main(node, "metadataType")).enumerate() {
            let name = source_type.attribute_ns("", "name")
                .filter(|name| !name.is_empty()).ok_or("CELL_METADATA_INVALID: metadata type has no name")?;
            let existing = target.children.iter().filter(|node| main(node, "metadataType"))
                .enumerate().find(|(_, node)| node.attribute_ns("", "name") == Some(name));
            let target_index = if let Some((index, existing)) = existing {
                if existing.fingerprint() != source_type.fingerprint() {
                    return Err("CELL_METADATA_TYPE_CONFLICT: the same native metadata type has conflicting definitions".into());
                }
                index + 1
            } else {
                target.push(source.detached_child(&source_types.detached_child(source_type)));
                target.children.iter().filter(|node| main(node, "metadataType")).count()
            };
            types.insert(u32::try_from(index + 1).map_err(|_| "CELL_METADATA_LIMIT")?,
                (u32::try_from(target_index).map_err(|_| "CELL_METADATA_LIMIT")?, name.to_owned()));
        }
        update_count(target, "metadataType");
    }
    let string_offset = append_table(root, &source, "metadataStrings", "s", |_| Ok(()))?;
    let mdx_offset = append_table(root, &source, "mdxMetadata", "mdx", |node| shift_mdx(node, string_offset))?;
    let mut future_offsets = BTreeMap::new();
    for future in source.children.iter().filter(|node| main(node, "futureMetadata")) {
        let name = future.attribute_ns("", "name").ok_or("CELL_METADATA_INVALID: future metadata has no name")?;
        if future_offsets.contains_key(name) { return Err("CELL_METADATA_INVALID: duplicate named future metadata".into()) }
        let index = root.children.iter().position(|node| main(node, "futureMetadata") && node.attribute_ns("", "name") == Some(name));
        let offset = if let Some(index) = index {
            let target = &mut root.children[index];
            let offset = u32::try_from(target.children.iter().filter(|node| main(node, "bk")).count()).map_err(|_| "CELL_METADATA_LIMIT")?;
            for block in &future.children { target.push(source.detached_child(&future.detached_child(block))); }
            update_count(target, "bk");
            offset
        } else {
            root.insert_before(|node| main(node, "cellMetadata") || main(node, "valueMetadata") || main(node, "extLst"), source.detached_child(future));
            0
        };
        future_offsets.insert(name.to_owned(), offset);
    }
    let remap = |node: &mut Element| -> Result<(), String> {
        for record in node.children.iter_mut().filter(|node| main(node, "rc")) {
            let kind = record.attribute_ns("", "t").and_then(|value| value.parse::<u32>().ok())
                .and_then(|index| types.get(&index)).ok_or("CELL_METADATA_INVALID: record has no known metadata type")?;
            record.set_attr("t", kind.0.to_string());
            if let Some(offset) = future_offsets.get(&kind.1) { add_index(record, "v", *offset)?; }
            else if kind.1 == "XLMDX" { add_index(record, "v", mdx_offset)?; }
            else if mdx_offset != 0 {
                return Err("CELL_METADATA_UNMAPPED: an unknown metadata type needs its own index adapter".into());
            }
        }
        Ok(())
    };
    let cell_offset = append_table(root, &source, "cellMetadata", "bk", remap)?;
    let value_offset = append_table(root, &source, "valueMetadata", "bk", remap)?;
    for node in &source.children {
        if ["metadataTypes", "metadataStrings", "mdxMetadata", "futureMetadata", "cellMetadata", "valueMetadata"].iter().any(|name| main(node, name)) { continue; }
        if let Some(existing) = root.children.iter().find(|existing| existing.name == node.name && existing.namespace == node.namespace) {
            if existing.fingerprint() != node.fingerprint() {
                return Err("CELL_METADATA_UNMAPPED: conflicting unknown metadata extensions require an index adapter".into());
            }
        } else { root.push(source.detached_child(node)); }
    }
    Ok(TableMapping { cell_offset, value_offset, ..original })
}
