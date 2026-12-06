//! Bounded provenance for an XLSX metadata table and its actual OPC dependencies.

use std::collections::BTreeSet;
use std::io::{self, Write};

use serde::{Deserialize, Serialize};

use crate::conditional_format_xml::{self as xml, Element, MAIN_NAMESPACE, STRICT_MAIN_NAMESPACE};
use crate::document_drawing_package::Package;

pub const MAX_SOURCE_BYTES: usize = 16 * 1024 * 1024;
pub const MAX_TOTAL_SOURCE_BYTES: usize = 64 * 1024 * 1024;
/// Aggregate decoded dependencies across all source relationship owners.
pub const MAX_TOTAL_RESOURCE_BYTES: usize = 128 * 1024 * 1024;
pub const MAX_SOURCES: usize = 64;

/// Independent tables are retained once per workbook, rather than once per formula.
#[derive(Clone, Debug, Default, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct CellMetadataCatalog {
    pub version: u32,
    pub sources: Vec<CellMetadataSource>,
}

/// Original metadata XML and the two relationship owners associated with it.
#[derive(Clone, Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct CellMetadataSource {
    pub id: String,
    pub xml: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub package: Option<Package>,
    /// Rich-value tables are related from the workbook, rather than metadata.xml.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub workbook_package: Option<Package>,
}

/// Cell and value metadata use separate one-based tables in the same source.
#[derive(Clone, Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct CellMetadataBinding {
    pub version: u32,
    pub source_id: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub cell_index: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub value_index: Option<u32>,
}

pub(super) fn main(node: &Element, name: &str) -> bool {
    node.is(MAIN_NAMESPACE, name) || node.is(STRICT_MAIN_NAMESPACE, name)
}

pub(super) fn parse(source: &str) -> Result<Element, String> {
    if source.len() > MAX_SOURCE_BYTES {
        return Err("CELL_METADATA_LIMIT: source XML exceeds 16 MiB".into());
    }
    let root = xml::parse(source)?;
    if !main(&root, "metadata") {
        return Err("CELL_METADATA_INVALID: invalid metadata root".into());
    }
    for name in ["metadataTypes", "metadataStrings", "mdxMetadata", "cellMetadata", "valueMetadata"] {
        if root.children.iter().filter(|node| main(node, name)).count() > 1 {
            return Err(format!("CELL_METADATA_INVALID: duplicate {name} table"));
        }
    }
    Ok(root)
}

impl CellMetadataSource {
    /// Compare retained bytes and dependency fields after a deduplication ID matches.
    pub fn same_content(&self, other: &Self) -> bool {
        let relationships_equal = |left: &[crate::document_drawing_package::Relationship],
            right: &[crate::document_drawing_package::Relationship]| {
            left.len() == right.len() && left.iter().zip(right).all(|(left, right)|
                left.id == right.id && left.kind == right.kind && left.target == right.target
                    && left.external == right.external)
        };
        let packages_equal = |left: Option<&Package>, right: Option<&Package>| match (left, right) {
            (None, None) => true,
            (Some(left), Some(right)) => left.version == right.version && left.owner_part == right.owner_part
                && relationships_equal(&left.relationships, &right.relationships)
                && left.parts.len() == right.parts.len() && left.parts.iter().zip(&right.parts).all(|(left, right)|
                    left.part_name == right.part_name && left.content_type == right.content_type
                        && left.data_base64 == right.data_base64
                        && relationships_equal(&left.relationships, &right.relationships)),
            _ => false,
        };
        self.xml == other.xml && packages_equal(self.package.as_ref(), other.package.as_ref())
            && packages_equal(self.workbook_package.as_ref(), other.workbook_package.as_ref())
    }

    /// Assign a deterministic source identity including every retained dependency.
    /// The identity is a deduplication guard, not a cryptographic integrity proof.
    pub fn new(xml: String, package: Option<Package>, workbook_package: Option<Package>) -> Result<Self, String> {
        parse(&xml)?;
        let mut source = Self { id: String::new(), xml, package, workbook_package };
        for package in [&source.package, &source.workbook_package].into_iter().flatten() {
            package.validate()?;
        }
        source.id = source.identity()?;
        Ok(source)
    }

    fn identity(&self) -> Result<String, String> {
        let mut digest = SourceDigest(0xcbf29ce484222325);
        serde_json::to_writer(&mut digest, &(&self.xml, &self.package, &self.workbook_package))
            .map_err(|error| error.to_string())?;
        Ok(format!("cell-metadata-{:016x}", digest.0))
    }

    pub fn validate(&self) -> Result<(), String> {
        parse(&self.xml)?;
        if self.id != self.identity()? {
            return Err("CELL_METADATA_INVALID: source identity does not match retained XML/resources".into());
        }
        for package in [&self.package, &self.workbook_package].into_iter().flatten() {
            package.validate()?;
        }
        Ok(())
    }
}

impl CellMetadataCatalog {
    /// Create an imported catalog with one actual metadata source.
    pub fn new(source: CellMetadataSource) -> Self {
        Self { version: 1, sources: vec![source] }
    }

    pub fn validate(&self) -> Result<(), String> {
        if self.version != 1 || self.sources.is_empty() || self.sources.len() > MAX_SOURCES {
            return Err("CELL_METADATA_INVALID: invalid source catalog version/count".into());
        }
        let mut ids = BTreeSet::new();
        let mut bytes = 0usize;
        let mut resource_bytes = 0usize;
        for source in &self.sources {
            bytes = bytes.checked_add(source.xml.len())
                .filter(|&bytes| bytes <= MAX_TOTAL_SOURCE_BYTES)
                .ok_or("CELL_METADATA_LIMIT: source catalog XML exceeds 64 MiB")?;
            if !ids.insert(&source.id) {
                return Err("CELL_METADATA_INVALID: duplicate source identity".into());
            }
            source.validate()?;
            for package in [&source.package, &source.workbook_package].into_iter().flatten() {
                for part in &package.parts {
                    // validate() above has checked canonical Base64 and padding.
                    let padding = usize::from(part.data_base64.ends_with('='))
                        + usize::from(part.data_base64.ends_with("=="));
                    let decoded = (part.data_base64.len() / 4 * 3).saturating_sub(padding);
                    resource_bytes = resource_bytes.checked_add(decoded)
                        .filter(|&size| size <= MAX_TOTAL_RESOURCE_BYTES)
                        .ok_or("CELL_METADATA_LIMIT: source catalog dependencies exceed 128 MiB")?;
                }
            }
        }
        Ok(())
    }
}

impl CellMetadataBinding {
    pub fn new(source_id: String, cell_index: Option<u32>, value_index: Option<u32>) -> Self {
        Self { version: 1, source_id, cell_index, value_index }
    }

    pub fn validate(&self) -> Result<(), String> {
        if self.version != 1 || self.source_id.is_empty() || self.source_id.len() > 128
            || self.cell_index == Some(0) || self.value_index == Some(0)
            || self.cell_index.is_none() && self.value_index.is_none() {
            return Err("CELL_METADATA_INVALID: invalid cell source/index binding".into());
        }
        Ok(())
    }
}

struct SourceDigest(u64);

impl Write for SourceDigest {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        for byte in bytes {
            self.0 ^= u64::from(*byte);
            self.0 = self.0.wrapping_mul(0x100000001b3);
        }
        Ok(bytes.len())
    }

    fn flush(&mut self) -> io::Result<()> { Ok(()) }
}
