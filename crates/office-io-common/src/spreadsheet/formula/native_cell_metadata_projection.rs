//! Select real cm/vm records and dependencies before exporting a clipboard.
//! Metadata/MDX indexes follow ONLYOFFICE core 17bd0351dd, Workbook/Metadata.cpp.
//! Rich-value graphs follow MS-XLSX 2.6.175/176 and 2.3.6.3; opaque extensions
//! keep their source scope instead of being discarded or silently classified.

use std::collections::{BTreeMap, BTreeSet};

use serde::{Deserialize, Serialize};

use crate::conditional_format_xml::Element;
use crate::document_drawing_package::{self as native, Package};

use super::projection_resources;
use super::projection_tables::{self as tables, index, unmapped};
use super::source::{self, CellMetadataBinding, CellMetadataCatalog, CellMetadataSource, main};

/// One original source can produce a compact source with separately remapped cm/vm.
#[derive(Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct CellMetadataIndexProjection {
    pub source_id: String,
    pub target_source_id: String,
    pub cell_indices: Vec<[u32; 2]>,
    pub value_indices: Vec<[u32; 2]>,
}

/// Whole-source fallbacks require the caller to recheck the original read scope.
/// Standard dynamic, MDX, scalar rich values and local images use compact sources.
#[derive(Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct CellMetadataProjection {
    pub catalog: CellMetadataCatalog,
    pub mappings: Vec<CellMetadataIndexProjection>,
    pub retained_sources: Vec<String>,
}

#[derive(Default)]
struct Selection { cells: BTreeSet<u32>, values: BTreeSet<u32> }

fn projected_package(source: Option<&Package>, root: &Element) -> Result<Option<Package>, String> {
    let refs = native::references(root);
    if refs.is_empty() { return Ok(None); }
    let source = source.ok_or("CELL_METADATA_INVALID: selected metadata relationships have no source package")?;
    native::capture(&source.owner_part, root, &source.relationships, |name| {
        let part = source.parts.iter().find(|part| part.part_name.eq_ignore_ascii_case(name))
            .ok_or("CELL_METADATA_INVALID: projected dependency is absent")?;
        Ok((part.content_type.clone(), native::decode(&part.data_base64)?, part.relationships.clone()))
    }).map(Some)
}

fn source_projection(source: &CellMetadataSource, selected: &Selection)
    -> Result<(CellMetadataSource, BTreeMap<u32, u32>, BTreeMap<u32, u32>), String> {
    let original = source::parse(&source.xml)?;
    let known = ["metadataTypes", "metadataStrings", "mdxMetadata", "futureMetadata", "cellMetadata", "valueMetadata"];
    if original.children.iter().any(|node| !known.iter().any(|name| main(node, name))) {
        return Err(unmapped("an opaque root extension requires the original source scope"));
    }
    let mut root = tables::envelope(&original, &[])?;
    let mut selected_types = BTreeSet::new();
    let mut selected_mdx = BTreeSet::new();
    let mut selected_future = BTreeMap::<String, BTreeSet<u32>>::new();
    let mut blocks = Vec::new();
    let mut cell_mapping = BTreeMap::new();
    let mut value_mapping = BTreeMap::new();
    let types = tables::table(&original, "metadataTypes")?;
    for (name, selected) in [("cellMetadata", &selected.cells), ("valueMetadata", &selected.values)] {
        if selected.is_empty() { continue; }
        let (block, mapping) = tables::select(tables::table(&original, name)?, "bk", selected, 1)?;
        for cell in &block.children {
            if cell.children.iter().any(|node| !main(node, "rc")) {
                return Err(unmapped("an opaque cell block requires its original source scope"));
            }
            for record in &cell.children {
                let kind = index(record, "t")?;
                let node = types.children.iter().filter(|node| main(node, "metadataType"))
                    .nth(kind.checked_sub(1).ok_or("CELL_METADATA_INVALID: metadata type is one-based")? as usize)
                    .ok_or("CELL_METADATA_INVALID: metadata record type is outside its source")?;
                let name = node.attribute_ns("", "name").ok_or("CELL_METADATA_INVALID: metadata type has no name")?;
                selected_types.insert(kind);
                if name == "XLMDX" { selected_mdx.insert(index(record, "v")?); }
                else if matches!(name, "XLDAPR" | "XLRICHVALUE") {
                    selected_future.entry(name.to_owned()).or_default().insert(index(record, "v")?);
                } else { return Err(unmapped("the selected native type needs an index adapter")); }
            }
        }
        if name == "cellMetadata" { cell_mapping = mapping; } else { value_mapping = mapping; }
        blocks.push(block);
    }
    let (types, type_mapping) = tables::select(types, "metadataType", &selected_types, 1)?;
    let type_names = types.children.iter().enumerate().map(|(offset, node)| {
        (offset as u32 + 1, node.attribute_ns("", "name").unwrap_or("").to_owned())
    }).collect::<BTreeMap<_, _>>();
    root.push(types);
    let mut strings = BTreeSet::new();
    let mut connection_names = BTreeSet::new();
    let mut mdx = None;
    let mut mdx_mapping = BTreeMap::new();
    if !selected_mdx.is_empty() {
        let (projected, mapping) = tables::select(tables::table(&original, "mdxMetadata")?, "mdx", &selected_mdx, 0)?;
        for node in &projected.children {
            tables::mdx_strings(node, &mut strings)?;
            let connection = index(node, "n")? as usize;
            let table = tables::table(&original, "metadataStrings")?;
            let name = table.children.iter().filter(|node| main(node, "s")).nth(connection)
                .and_then(|node| node.attribute_ns("", "v"))
                .ok_or("CELL_METADATA_INVALID: MDX connection string is absent")?;
            connection_names.insert(name.to_owned());
        }
        mdx = Some(projected); mdx_mapping = mapping;
    }
    if !strings.is_empty() {
        let (table, mapping) = tables::select(tables::table(&original, "metadataStrings")?, "s", &strings, 0)?;
        root.push(table);
        if let Some(mdx) = &mut mdx {
            for node in &mut mdx.children { tables::remap_mdx_strings(node, &mapping)?; }
        }
    }
    if let Some(mdx) = mdx { root.push(mdx); }
    let mut future_mappings = BTreeMap::new();
    let mut rich_values = BTreeSet::new();
    for (name, selected) in &selected_future {
        let candidates = original.children.iter().filter(|node| main(node, "futureMetadata")
            && node.attribute_ns("", "name") == Some(name.as_str())).collect::<Vec<_>>();
        if candidates.len() != 1 { return Err(unmapped("an ambiguous future metadata table needs its original scope")); }
        let (table, mapping) = tables::select(candidates[0], "bk", selected, 0)?;
        projection_resources::future_references(&table, name, &mut rich_values)?;
        future_mappings.insert(name.clone(), mapping);
        root.push(table);
    }
    for mut table in blocks {
        for block in &mut table.children {
            for record in &mut block.children {
                tables::remap(record, "t", &type_mapping)?;
                let kind = &type_names[&index(record, "t")?];
                let mapping = if kind == "XLMDX" { &mdx_mapping } else {
                    future_mappings.get(kind).ok_or("CELL_METADATA_INVALID: projected future type is absent")?
                };
                tables::remap(record, "v", mapping)?;
            }
        }
        root.push(table);
    }
    let (workbook_package, rich_mapping) = projection_resources::project_workbook(
        source.workbook_package.as_ref(), &rich_values, &connection_names)?;
    projection_resources::remap_rich_values(&mut root, &rich_mapping)?;
    let package = projected_package(source.package.as_ref(), &root)?;
    root.validate_fragment()?;
    if root.rendered_size() > source::MAX_SOURCE_BYTES { return Err("CELL_METADATA_LIMIT: projected source exceeds 16 MiB".into()); }
    Ok((CellMetadataSource::new(root.render(), package, workbook_package)?, cell_mapping, value_mapping))
}

/// Project selected author-cell bindings without importing data from unrelated cells.
/// Unknown schema extensions are retained only with an explicit whole-source read scope.
pub fn project(catalog: &CellMetadataCatalog, bindings: &[CellMetadataBinding])
    -> Result<CellMetadataProjection, String> {
    catalog.validate()?;
    if bindings.is_empty() || bindings.len() > 1_000_000 {
        return Err("CELL_METADATA_LIMIT: projection requires between 1 and 1000000 bindings".into());
    }
    let mut selected = BTreeMap::<String, Selection>::new();
    for binding in bindings {
        binding.validate()?;
        let indexes = selected.entry(binding.source_id.clone()).or_default();
        if let Some(index) = binding.cell_index { indexes.cells.insert(index); }
        if let Some(index) = binding.value_index { indexes.values.insert(index); }
    }
    if selected.keys().any(|id| !catalog.sources.iter().any(|source| &source.id == id)) {
        return Err("CELL_METADATA_INVALID: projection refers to a missing source".into());
    }
    let mut sources = Vec::<CellMetadataSource>::new();
    let mut mappings = Vec::new();
    let mut retained_sources = Vec::new();
    for source in &catalog.sources {
        let Some(selected) = selected.get(&source.id) else { continue };
        let (next, cells, values) = match source_projection(source, selected) {
            Ok(projected) => projected,
            Err(reason) if reason.starts_with("CELL_METADATA_PROJECT_UNMAPPED:") => {
                let part = super::part::MetadataPart::new(Some(&CellMetadataCatalog::new(source.clone())))?;
                for binding in bindings.iter().filter(|binding| binding.source_id == source.id) { part.indexes(binding)?; }
                retained_sources.push(source.id.clone());
                (source.clone(), selected.cells.iter().map(|&index| (index, index)).collect(),
                    selected.values.iter().map(|&index| (index, index)).collect())
            },
            Err(reason) => return Err(reason),
        };
        mappings.push(CellMetadataIndexProjection { source_id: source.id.clone(), target_source_id: next.id.clone(),
            cell_indices: cells.into_iter().map(|(old, next)| [old, next]).collect(),
            value_indices: values.into_iter().map(|(old, next)| [old, next]).collect() });
        if let Some(existing) = sources.iter().find(|existing| existing.id == next.id) {
            if !existing.same_content(&next) { return Err("CELL_METADATA_INVALID: projected source identities collide".into()); }
        } else { sources.push(next); }
    }
    let catalog = CellMetadataCatalog { version: 1, sources };
    catalog.validate()?;
    Ok(CellMetadataProjection { catalog, mappings, retained_sources })
}
