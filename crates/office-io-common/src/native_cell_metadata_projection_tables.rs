//! Source-scoped table selection; unreferenced records never enter a clipboard.

use std::collections::{BTreeMap, BTreeSet};

use crate::conditional_format_xml::Element;

use super::source::main;

pub(super) fn unmapped(reason: &str) -> String {
    format!("CELL_METADATA_PROJECT_UNMAPPED: {reason}")
}

pub(super) fn index(node: &Element, name: &str) -> Result<u32, String> {
    node.attribute_ns("", name).and_then(|value| value.parse().ok())
        .ok_or_else(|| format!("CELL_METADATA_INVALID: missing or malformed {name} index"))
}

pub(super) fn envelope(source: &Element, names: &[&str]) -> Result<Element, String> {
    if source.attrs.keys().any(|name| name != "xmlns" && !name.starts_with("xmlns:")
        && !names.contains(&name.as_str()) && source.attribute_namespaces.get(name)
            .map(String::as_str) != Some("http://schemas.openxmlformats.org/markup-compatibility/2006")) {
        return Err(unmapped("an opaque table attribute requires its original source scope"));
    }
    Ok(Element { name: source.name.clone(), qualified_name: source.qualified_name.clone(),
        namespace: source.namespace.clone(), attrs: source.attrs.clone(),
        attribute_namespaces: source.attribute_namespaces.clone(), ..Element::default() })
}

pub(super) fn select(table: &Element, entry: &str, selected: &BTreeSet<u32>, first: u32)
    -> Result<(Element, BTreeMap<u32, u32>), String> {
    if table.children.iter().any(|node| !node.is(&table.namespace, entry)) {
        return Err(unmapped("an opaque table extension requires its original source scope"));
    }
    let mut target = envelope(table, &["name", "count"])?;
    let mut mapping = BTreeMap::new();
    for (offset, node) in table.children.iter().enumerate() {
        let old = u32::try_from(offset).ok().and_then(|offset| offset.checked_add(first))
            .ok_or("CELL_METADATA_LIMIT: table indexes exceed u32")?;
        if !selected.contains(&old) { continue; }
        let next = u32::try_from(target.children.len()).ok().and_then(|offset| offset.checked_add(first))
            .ok_or("CELL_METADATA_LIMIT: projected table indexes exceed u32")?;
        mapping.insert(old, next);
        target.push(table.detached_child(node));
    }
    if mapping.len() != selected.len() {
        return Err("CELL_METADATA_INVALID: selected metadata index is outside its source table".into());
    }
    if table.attribute_ns("", "count").is_some() {
        target.set_attr("count", target.children.len().to_string());
    }
    Ok((target, mapping))
}

pub(super) fn remap(node: &mut Element, name: &str, mapping: &BTreeMap<u32, u32>)
    -> Result<(), String> {
    let next = mapping.get(&index(node, name)?).ok_or("CELL_METADATA_INVALID: projected index has no retained target")?;
    node.set_attr(name, next.to_string());
    Ok(())
}

pub(super) fn mdx_strings(node: &Element, values: &mut BTreeSet<u32>) -> Result<(), String> {
    let names = super::merge::mdx_string_attributes(node);
    if !["mdx", "t", "ms", "p", "k", "n"].iter().any(|name| main(node, name)) {
        return Err(unmapped("an unknown MDX node needs a string-index adapter"));
    }
    for name in names {
        if node.attribute_ns("", name).is_some() { values.insert(index(node, name)?); }
    }
    for child in &node.children { mdx_strings(child, values)?; }
    Ok(())
}

pub(super) fn remap_mdx_strings(node: &mut Element, mapping: &BTreeMap<u32, u32>)
    -> Result<(), String> {
    for name in super::merge::mdx_string_attributes(node) {
        if node.attribute_ns("", name).is_some() { remap(node, name, mapping)?; }
    }
    for child in &mut node.children { remap_mdx_strings(child, mapping)?; }
    Ok(())
}

pub(super) fn table<'a>(root: &'a Element, name: &str) -> Result<&'a Element, String> {
    root.children.iter().find(|node| main(node, name))
        .ok_or_else(|| format!("CELL_METADATA_INVALID: missing {name} table"))
}
