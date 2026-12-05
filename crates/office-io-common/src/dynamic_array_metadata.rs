//! Native XLSX dynamic arrays use a cell metadata record (`cm`), not a CSE flag.
//! Structure adapted from ONLYOFFICE Workbook/Metadata.cpp (metadata records,
//! blocks, future metadata and dynamicArrayProperties); see the XML data NOTICE.

use std::collections::BTreeMap;

use serde::{Deserialize, Serialize};

use crate::conditional_format_xml::{self as xml, Element, MAIN_NAMESPACE, STRICT_MAIN_NAMESPACE};

const DYNAMIC_KIND: &str = "XLDAPR";
const DYNAMIC_NAMESPACE: &str =
    "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";
const DYNAMIC_EXTENSION: &str = "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}";

/// A recognized dynamic array record, with the optional collapsed bit normalized.
#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[non_exhaustive]
pub struct DynamicArrayProperties {
    pub collapsed: bool,
}

impl DynamicArrayProperties {
    /// Build a standard XLSX dynamic-array record.
    pub fn new(collapsed: bool) -> Self {
        Self { collapsed }
    }

    /// Index in the canonical two-record metadata part written by this project.
    pub fn canonical_index(self) -> u8 {
        1 + u8::from(self.collapsed)
    }
}

fn main(node: &Element, name: &str) -> bool {
    node.is(MAIN_NAMESPACE, name) || node.is(STRICT_MAIN_NAMESPACE, name)
}

fn one<'a>(parent: &'a Element, name: &str) -> Option<&'a Element> {
    let mut nodes = parent.children.iter().filter(|node| main(node, name));
    let first = nodes.next()?;
    nodes.next().is_none().then_some(first)
}

fn flag(value: &str) -> Option<bool> {
    match value.trim() {
        "1" | "true" => Some(true),
        "0" | "false" => Some(false),
        _ => None,
    }
}

fn dynamic_block(block: &Element) -> Option<DynamicArrayProperties> {
    if !main(block, "bk") || block.children.len() != 1 {
        return None;
    }
    let list = one(block, "extLst")?;
    let extension = one(list, "ext")?;
    if list.children.len() != 1
        || extension.children.len() != 1
        || !extension
            .attribute_ns("", "uri")?
            .eq_ignore_ascii_case(DYNAMIC_EXTENSION)
    {
        return None;
    }
    let prop = &extension.children[0];
    if !prop.is(DYNAMIC_NAMESPACE, "dynamicArrayProperties")
        || !prop.children.is_empty()
        || !flag(prop.attribute_ns("", "fDynamic")?)?
        || prop.attrs.keys().any(|key| {
            !matches!(key.as_str(), "fDynamic" | "fCollapsed" | "xmlns")
                && !key.starts_with("xmlns:")
        })
    {
        return None;
    }
    Some(DynamicArrayProperties::new(
        match prop.attribute_ns("", "fCollapsed") {
            Some(value) => flag(value)?,
            None => false,
        },
    ))
}

/// Read pure dynamic-array cell records, resolving `cm` (one-based) through
/// `cellMetadata/bk/rc` to the metadata type (one-based) and future block (zero-based).
/// Mixed/unknown records are not returned and may not be rewritten as CSE.
pub fn recognized_cells(source: &str) -> Result<BTreeMap<u32, DynamicArrayProperties>, String> {
    let root = xml::parse(source)?;
    if !main(&root, "metadata") {
        return Err("Invalid XLSX cell metadata root".into());
    }
    let Some(types) = one(&root, "metadataTypes") else {
        return Ok(BTreeMap::new());
    };
    let type_index = |index: usize| u32::try_from(index + 1).ok();
    let mut dynamic_types = types
        .children
        .iter()
        .enumerate()
        .filter_map(|(index, node)| {
            (main(node, "metadataType")
                && node.attribute_ns("", "name") == Some(DYNAMIC_KIND)
                && node.attribute_ns("", "cellMeta").and_then(flag) == Some(true))
            .then(|| type_index(index))
            .flatten()
        });
    let Some(kind) = dynamic_types.next() else {
        return Ok(BTreeMap::new());
    };
    if dynamic_types.next().is_some() {
        return Err("Ambiguous XLSX dynamic cell metadata type".into());
    }
    let mut future = root.children.iter().filter(|node| {
        main(node, "futureMetadata") && node.attribute_ns("", "name") == Some(DYNAMIC_KIND)
    });
    let Some(blocks) = future.next() else {
        return Ok(BTreeMap::new());
    };
    if future.next().is_some() {
        return Err("Ambiguous XLSX dynamic future metadata".into());
    }
    let Some(cells) = one(&root, "cellMetadata") else {
        return Ok(BTreeMap::new());
    };
    Ok(cells
        .children
        .iter()
        .enumerate()
        .filter_map(|(index, cell)| {
            if !main(cell, "bk") || cell.children.len() != 1 {
                return None;
            }
            let record = one(cell, "rc")?;
            if !record.children.is_empty()
                || record.attribute_ns("", "t")?.parse::<u32>().ok()? != kind
            {
                return None;
            }
            let block = blocks
                .children
                .get(record.attribute_ns("", "v")?.parse::<usize>().ok()?)?;
            Some((type_index(index)?, dynamic_block(block)?))
        })
        .collect())
}

/// Produce standard cell metadata; individual cells refer to its canonical indexes.
pub fn canonical_part() -> String {
    format!(
        concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            r#"<metadata xmlns="{main}" xmlns:xda="{dynamic}">"#,
            r#"<metadataTypes count="1"><metadataType name="{kind}" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>"#,
            r#"<futureMetadata name="{kind}" count="2">"#,
            r#"<bk><extLst><ext uri="{extension}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk>"#,
            r#"<bk><extLst><ext uri="{extension}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="1"/></ext></extLst></bk>"#,
            r#"</futureMetadata><cellMetadata count="2"><bk><rc t="1" v="0"/></bk><bk><rc t="1" v="1"/></bk></cellMetadata></metadata>"#,
        ),
        main = MAIN_NAMESPACE,
        dynamic = DYNAMIC_NAMESPACE,
        kind = DYNAMIC_KIND,
        extension = DYNAMIC_EXTENSION
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn resolves_one_based_cell_records_and_refuses_unknown_or_mixed_metadata() {
        let original = canonical_part();
        let parsed = recognized_cells(&original).expect("valid cell metadata");
        assert_eq!(parsed.get(&1), Some(&DynamicArrayProperties::new(false)));
        assert_eq!(parsed.get(&2), Some(&DynamicArrayProperties::new(true)));
        let mixed = original.replace(
            r#"<rc t="1" v="0"/>"#,
            r#"<rc t="1" v="0"/><rc t="1" v="1"/>"#,
        );
        let parsed = recognized_cells(&mixed).expect("valid XML with a mixed record");
        assert_eq!(parsed.keys().copied().collect::<Vec<_>>(), [2]);
        let wrong_extension = original.replace(DYNAMIC_EXTENSION, "{unknown}");
        assert!(
            recognized_cells(&wrong_extension)
                .expect("valid metadata XML")
                .is_empty(),
            "an unrelated extension cannot prove an array dynamic"
        );
    }
}
