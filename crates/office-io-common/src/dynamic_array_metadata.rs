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
    if !main(block, "bk") {
        return None;
    }
    let list = one(block, "extLst")?;
    let mut extensions = list.children.iter().filter(|node| {
        main(node, "ext") && node.attribute_ns("", "uri")
            .is_some_and(|uri| uri.eq_ignore_ascii_case(DYNAMIC_EXTENSION))
    });
    let extension = extensions.next()?;
    if extensions.next().is_some() {
        return None;
    }
    let mut properties = extension.children.iter()
        .filter(|node| node.is(DYNAMIC_NAMESPACE, "dynamicArrayProperties"));
    let prop = properties.next()?;
    if properties.next().is_some() || !flag(prop.attribute_ns("", "fDynamic")?)? {
        return None;
    }
    Some(DynamicArrayProperties::new(
        match prop.attribute_ns("", "fCollapsed") {
            Some(value) => flag(value)?,
            None => false,
        },
    ))
}

/// Read dynamic-array cell records, resolving `cm` (one-based) through
/// `cellMetadata/bk/rc` to the metadata type (one-based) and future block (zero-based).
/// A mixed block is recognized only when it has one unambiguous XLDAPR record.
/// Unrelated records and extensions remain in the retained metadata part.
pub fn recognized_cells(source: &str) -> Result<BTreeMap<u32, DynamicArrayProperties>, String> {
    let root = xml::parse(source)?;
    recognized_cells_in(&root)
}

pub(crate) fn recognized_cells_in(root: &Element) -> Result<BTreeMap<u32, DynamicArrayProperties>, String> {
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
        .filter(|node| main(node, "metadataType"))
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
        .filter(|node| main(node, "bk"))
        .enumerate()
        .filter_map(|(index, cell)| {
            let mut records = cell.children.iter().filter(|node| {
                main(node, "rc") && node.attribute_ns("", "t")
                    .and_then(|value| value.parse::<u32>().ok()) == Some(kind)
            });
            let record = records.next()?;
            if records.next().is_some() || !record.children.is_empty() {
                return None;
            }
            let block = blocks
                .children
                .iter()
                .filter(|node| main(node, "bk"))
                .nth(record.attribute_ns("", "v")?.parse::<usize>().ok()?)?;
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
    fn resolves_one_based_cell_records_and_refuses_ambiguous_dynamic_metadata() {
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

    #[test]
    fn recognizes_a_dynamic_record_without_discarding_unrelated_records_and_extensions() {
        let source = canonical_part()
            .replace("<metadataTypes count=\"1\">", "<metadataTypes count=\"2\">")
            .replace("</metadataTypes>", "<metadataType name=\"VENDOR\" cellMeta=\"1\"/></metadataTypes>")
            .replace(r#"<rc t="1" v="0"/>"#, r#"<rc t="2" v="0"/><rc t="1" v="0"/>"#)
            .replace("</extLst>", "<ext uri=\"vendor\"><v:other xmlns:v=\"urn:vendor\"/></ext></extLst>");
        let parsed = recognized_cells(&source).expect("mixed metadata XML remains valid");
        assert_eq!(parsed.get(&1), Some(&DynamicArrayProperties::new(false)),
            "an unrelated rc does not change the unique dynamic array intent");
        assert_eq!(parsed.get(&2), Some(&DynamicArrayProperties::new(true)),
            "the original one-based cell indexes remain authoritative");
    }
}
