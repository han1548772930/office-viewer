//! Migrate only two exact historical reader flags, on an owned export candidate.
//! Current column XML is authoritative; conflicting author edits remain rejected.
use super::{invalid, source_xml};
use crate::ExportError;
use serde_json::Value;
#[cfg(test)]
use serde_json::json;

#[cfg(test)]
const OLD_WIDTHS: &str = office_io_common::document_section_migration::LEGACY_EXPLICIT_COLUMNS;
#[cfg(test)]
const OLD_GAP: &str = office_io_common::document_section_migration::LEGACY_IMPLICIT_GAP;
fn native_number(
    root: &source_xml::Element,
    key: &str,
    default: Option<u32>,
) -> Result<u32, ExportError> {
    root.attribute(key)
        .map(|value| {
            value
                .parse::<u32>()
                .map_err(|_| invalid("legacy columns contain an invalid native measurement"))
        })
        .transpose()?
        .or(default)
        .ok_or_else(|| invalid("legacy native column has no width"))
}
fn contains_word(node: &source_xml::Element) -> bool {
    node.namespace == source_xml::WORD_NAMESPACE || node.children().any(contains_word)
}
fn current_columns(xml: &str, only_columns: bool) -> Result<source_xml::Element, ExportError> {
    if xml.len() > 1024 * 1024 {
        return Err(invalid("legacy column source exceeds the migration budget"));
    }
    // The legacy Duke sectPr fragment used the canonical w prefix inherited
    // from its part. Resolve only that documented vocabulary; foreign unbound
    // prefixes remain errors and are never assigned invented namespaces.
    let mut root = match source_xml::parse_xml(xml, true) {
        Ok(root) => root,
        Err(first) if !only_columns => {
            let wrapper = format!(
                "<migration xmlns:w=\"{}\">{xml}</migration>",
                source_xml::WORD_NAMESPACE
            );
            let wrapped =
                source_xml::parse_xml(&wrapper, true).map_err(|_| ExportError::invalid(first))?;
            let mut children = wrapped.children();
            let mut child = children
                .next()
                .filter(|_| wrapped.text().trim().is_empty())
                .ok_or_else(|| invalid("legacy source has no unique root"))?
                .clone();
            if children.next().is_some() {
                return Err(invalid("legacy source repeats section roots"));
            }
            if !child
                .attributes
                .iter()
                .any(|attribute| attribute.name == "xmlns:w")
            {
                child.attributes.push(source_xml::Attribute {
                    name: "xmlns:w".into(),
                    namespace: source_xml::XMLNS_NAMESPACE.into(),
                    local: "w".into(),
                    value: source_xml::WORD_NAMESPACE.into(),
                });
            }
            child
        }
        Err(error) => return Err(ExportError::invalid(error)),
    };
    source_xml::canonicalize_office_namespaces(&mut root).map_err(ExportError::invalid)?;
    if !only_columns {
        if !root.is_word("sectPr") {
            return Err(invalid(
                "legacy source is not the current section properties",
            ));
        }
        root = {
            let mut columns = root.children().filter(|node| node.is_word("cols"));
            let first = columns
                .next()
                .ok_or_else(|| invalid("legacy flagged source has no native columns"))?;
            if columns.next().is_some() {
                return Err(invalid("legacy source repeats native column definitions"));
            }
            let mut current = first.clone();
            for attribute in root
                .attributes
                .iter()
                .filter(|attribute| attribute.namespace == source_xml::XMLNS_NAMESPACE)
            {
                if !current
                    .attributes
                    .iter()
                    .any(|existing| existing.name == attribute.name)
                {
                    current.attributes.push(attribute.clone());
                }
            }
            current
        };
    }
    if !root.is_word("cols")
        || !root.text().trim().is_empty()
        || root.children().any(|node| {
            if node.is_word("col") {
                !node.text().trim().is_empty() || node.children().any(contains_word)
            } else {
                contains_word(node)
            }
        })
    {
        return Err(invalid("legacy columns contain unmapped Word content"));
    }
    Ok(root)
}

pub(super) fn migrate(model: &mut Value) -> Result<usize, ExportError> {
    office_io_common::document_section_migration::migrate_document_section_geometry(
        model,
        |xml, only_columns| {
            use office_io_common::document_section_migration::{
                DocumentSectionColumn, DocumentSectionColumnsSource,
            };
            let read = || -> Result<DocumentSectionColumnsSource, ExportError> {
                let root = current_columns(xml, only_columns)?;
                let unequal = match root.attribute("equalWidth") {
                    None | Some("1" | "true" | "on") => false,
                    Some("0" | "false" | "off") => true,
                    _ => return Err(invalid("legacy equal-width switch is invalid")),
                };
                let children = root
                    .children()
                    .filter(|node| node.is_word("col"))
                    .collect::<Vec<_>>();
                let count = if unequal {
                    children.len() as u32
                } else {
                    native_number(&root, "num", Some(1))?
                };
                let columns = if unequal {
                    Some(
                        children
                            .iter()
                            .map(|node| {
                                Ok(DocumentSectionColumn {
                                    width: f64::from(native_number(node, "w", None)?) / 15.0,
                                    padding_end: f64::from(native_number(node, "space", Some(0))?)
                                        / 15.0,
                                })
                            })
                            .collect::<Result<Vec<_>, ExportError>>()?,
                    )
                } else {
                    None
                };
                Ok(DocumentSectionColumnsSource {
                    count,
                    gap: f64::from(native_number(&root, "space", Some(720))?) / 15.0,
                    columns,
                    xml: root.render(Some(&std::collections::BTreeMap::from([(
                        "w".into(),
                        source_xml::WORD_NAMESPACE.into(),
                    )]))),
                })
            };
            read().map_err(|error| error.to_string())
        },
    )
    .map_err(ExportError::invalid)
}

#[cfg(test)]
#[path = "docx_section_legacy_geometry_tests.rs"]
mod tests;
