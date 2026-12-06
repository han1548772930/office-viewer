//! Retain mixed cell metadata and append changed dynamic records without renumbering originals.

use std::collections::BTreeMap;

use crate::conditional_format_xml::{self as xml, Element};
use crate::dynamic_array_metadata::{self, DynamicArrayProperties};

use super::merge::{self, TableMapping};
use super::source::{self, CellMetadataBinding, CellMetadataCatalog, CellMetadataSource, main};

/// An output table with a separate mapping for each imported workbook source.
pub struct MetadataPart {
    root: Element,
    mappings: BTreeMap<String, TableMapping>,
    dynamic: BTreeMap<u32, DynamicArrayProperties>,
    original: Option<String>,
    changed: bool,
}

impl MetadataPart {
    /// Combine retained sources; unchanged single-source output keeps its exact XML.
    pub fn new(catalog: Option<&CellMetadataCatalog>) -> Result<Self, String> {
        Self::with_sources(catalog, |_| Ok(None))
    }

    /// Materialize relationship references while keeping the original source identity.
    /// The callback returns XML only when it changed the source; identical rewritten
    /// XML never collapses independent cell/value table mappings.
    pub fn with_sources(catalog: Option<&CellMetadataCatalog>,
        mut transform: impl FnMut(&CellMetadataSource) -> Result<Option<String>, String>) -> Result<Self, String> {
        let mut mappings = BTreeMap::new();
        let (root, original, changed) = if let Some(catalog) = catalog {
            catalog.validate()?;
            let first = &catalog.sources[0];
            let transformed = transform(first)?;
            let mut changed = transformed.is_some();
            let mut root = source::parse(transformed.as_deref().unwrap_or(&first.xml))?;
            mappings.insert(first.id.clone(), merge::mapping(&root)?);
            for source in &catalog.sources[1..] {
                let transformed = transform(source)?;
                let source_root = source::parse(transformed.as_deref().unwrap_or(&source.xml))?;
                mappings.insert(source.id.clone(), merge::append(&mut root, source_root)?);
                changed = true;
            }
            (root, Some(first.xml.clone()), changed)
        } else {
            (xml::parse(&dynamic_array_metadata::canonical_part())?, None, false)
        };
        let dynamic = dynamic_array_metadata::recognized_cells_in(&root).unwrap_or_default();
        Ok(Self { root, mappings, dynamic, original, changed })
    }

    /// Resolve a source-scoped cell/value index without accidentally using another workbook's table.
    pub fn indexes(&self, binding: &CellMetadataBinding) -> Result<(Option<u32>, Option<u32>), String> {
        binding.validate()?;
        let mapping = self.mappings.get(&binding.source_id)
            .ok_or("CELL_METADATA_INVALID: cell refers to a missing metadata source")?;
        let resolve = |value: Option<u32>, count: u32, offset: u32| -> Result<Option<u32>, String> {
            value.map(|index| index.checked_add(offset).filter(|_| index > 0 && index <= count)
                .ok_or("CELL_METADATA_INVALID: cell metadata index is outside its source table".into())).transpose()
        };
        Ok((resolve(binding.cell_index, mapping.cell_count, mapping.cell_offset)?,
            resolve(binding.value_index, mapping.value_count, mapping.value_offset)?))
    }

    /// Update only dynamic intent in a mixed block; unrelated `rc` records remain attached.
    pub fn cell_index(&mut self, original: Option<u32>, desired: Option<DynamicArrayProperties>) -> Result<Option<u32>, String> {
        if original == Some(0) { return Err("CELL_METADATA_INVALID: cell metadata is one-based".into()) }
        if original.and_then(|index| self.dynamic.get(&index).copied()) == desired {
            return Ok(original);
        }
        if original.is_none() {
            if let Some(desired) = desired {
                if let Some((&index, _)) = self.dynamic.iter().find(|(index, properties)| {
                    **properties == desired && self.pure_cell(**index)
                }) { return Ok(Some(index)); }
            }
        }
        let mut block = if let Some(index) = original {
            let cells = self.root.children.iter().find(|node| main(node, "cellMetadata"))
                .ok_or("CELL_METADATA_INVALID: missing cell metadata table")?;
            let block = cells.children.iter().filter(|node| main(node, "bk")).nth(index as usize - 1)
                .ok_or("CELL_METADATA_INVALID: original cell metadata index is outside the output table")?;
            self.root.detached_child(&cells.detached_child(block))
        } else { Element::new(&self.root.namespace, "bk") };
        let kind = self.dynamic_type()?;
        block.replace_children(|node| main(node, "rc") && node.attribute_ns("", "t")
            .and_then(|value| value.parse::<u32>().ok()) == Some(kind), Vec::new());
        if let Some(desired) = desired {
            let value = self.append_future_block(desired)?;
            let mut record = Element::new(&self.root.namespace, "rc");
            record.set_attr("t", kind.to_string()); record.set_attr("v", value.to_string());
            block.push(record);
        } else if block.children.is_empty() && block.text.trim().is_empty()
            && block.attrs.keys().all(|key| key == "xmlns" || key.starts_with("xmlns:")) {
            return Ok(None);
        }
        let cells = merge::table_mut(&mut self.root, "cellMetadata");
        cells.push(block); merge::update_count(cells, "bk");
        let index = u32::try_from(cells.children.iter().filter(|node| main(node, "bk")).count())
            .map_err(|_| "CELL_METADATA_LIMIT: output cell metadata indexes exceed u32")?;
        if let Some(desired) = desired { self.dynamic.insert(index, desired); }
        self.changed = true;
        Ok(Some(index))
    }

    fn pure_cell(&self, index: u32) -> bool {
        let Some(block) = self.root.children.iter().find(|node| main(node, "cellMetadata"))
            .and_then(|cells| cells.children.iter().filter(|node| main(node, "bk")).nth(index as usize - 1))
        else { return false };
        if block.children.len() != 1 || !block.text.trim().is_empty()
            || block.attrs.keys().any(|key| key != "xmlns" && !key.starts_with("xmlns:")) {
            return false;
        }
        let record = &block.children[0];
        if !main(record, "rc") || !record.children.is_empty() || !record.text.trim().is_empty()
            || record.attrs.keys().any(|key| !matches!(key.as_str(), "t" | "v" | "xmlns")
                && !key.starts_with("xmlns:")) {
            return false;
        }
        let Some(value) = record.attribute_ns("", "v").and_then(|value| value.parse::<usize>().ok())
        else { return false };
        let Some(future) = self.root.children.iter().find(|node| main(node, "futureMetadata")
            && node.attribute_ns("", "name") == Some("XLDAPR"))
            .and_then(|future| future.children.iter().filter(|node| main(node, "bk")).nth(value))
        else { return false };
        let Some(properties) = self.dynamic.get(&index) else { return false };
        Self::standard_future(future, *properties)
    }

    fn standard_future(block: &Element, properties: DynamicArrayProperties) -> bool {
        let Ok(canonical) = xml::parse(&dynamic_array_metadata::canonical_part()) else { return false };
        let Some(standard) = canonical.children.iter().find(|node| main(node, "futureMetadata"))
            .and_then(|future| future.children.get(usize::from(properties.collapsed)))
        else { return false };
        let mut normalized = block.clone();
        merge::normalize_main_namespace(&mut normalized, &canonical.namespace);
        normalized.fingerprint() == standard.fingerprint()
    }

    fn dynamic_type(&mut self) -> Result<u32, String> {
        let types = merge::table_mut(&mut self.root, "metadataTypes");
        let mut existing = types.children.iter().filter(|node| main(node, "metadataType"))
            .enumerate().filter(|(_, node)| node.attribute_ns("", "name") == Some("XLDAPR"));
        if let Some((index, node)) = existing.next() {
            if existing.next().is_some() || !matches!(node.attribute_ns("", "cellMeta"), Some("1" | "true")) {
                return Err("CELL_METADATA_UNMAPPED: ambiguous or non-cell XLDAPR metadata type".into());
            }
            return u32::try_from(index + 1).map_err(|_| "CELL_METADATA_LIMIT".into());
        }
        let canonical = xml::parse(&dynamic_array_metadata::canonical_part())?;
        let node = canonical.child("metadataTypes").and_then(|types| types.children.first())
            .ok_or("CELL_METADATA_INVALID: canonical dynamic metadata type is missing")?;
        let mut node = canonical.detached_child(node);
        merge::normalize_main_namespace(&mut node, &types.namespace);
        types.push(node); merge::update_count(types, "metadataType");
        self.changed = true;
        u32::try_from(types.children.iter().filter(|node| main(node, "metadataType")).count())
            .map_err(|_| "CELL_METADATA_LIMIT".into())
    }

    fn append_future_block(&mut self, desired: DynamicArrayProperties) -> Result<u32, String> {
        let canonical = xml::parse(&dynamic_array_metadata::canonical_part())?;
        let standard = canonical.children.iter().find(|node| main(node, "futureMetadata"))
            .ok_or("CELL_METADATA_INVALID: canonical dynamic future metadata is missing")?;
        let index = self.root.children.iter().position(|node| main(node, "futureMetadata") && node.attribute_ns("", "name") == Some("XLDAPR"));
        if let Some(index) = index {
            let target = &mut self.root.children[index];
            if let Some((index, _)) = target.children.iter().filter(|node| main(node, "bk"))
                .enumerate().find(|(_, block)| Self::standard_future(block, desired)) {
                return u32::try_from(index).map_err(|_| "CELL_METADATA_LIMIT".into());
            }
            let next = u32::try_from(target.children.iter().filter(|node| main(node, "bk")).count())
                .map_err(|_| "CELL_METADATA_LIMIT")?;
            let mut block = canonical.detached_child(&standard.children[usize::from(desired.collapsed)]);
            merge::normalize_main_namespace(&mut block, &target.namespace);
            target.push(block);
            merge::update_count(target, "bk");
            self.changed = true;
            Ok(next)
        } else {
            let mut standard = canonical.detached_child(standard);
            merge::normalize_main_namespace(&mut standard, &self.root.namespace);
            self.root.insert_before(|node| main(node, "cellMetadata") || main(node, "valueMetadata") || main(node, "extLst"), standard);
            self.changed = true;
            Ok(u32::from(desired.collapsed))
        }
    }

    /// Serialize only after checking canonical output budgets.
    pub fn to_xml(&self) -> Result<String, String> {
        if !self.changed { if let Some(original) = &self.original { return Ok(original.clone()) } }
        self.root.validate_fragment()?;
        if self.root.rendered_size() > source::MAX_SOURCE_BYTES {
            return Err("CELL_METADATA_LIMIT: merged output XML exceeds 16 MiB".into());
        }
        Ok(self.root.render())
    }
}
