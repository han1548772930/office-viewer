//! Typed character-font context for native directory regeneration.

use std::collections::BTreeSet;

use duke_pages::parse::ParsedStyleSheet;
use office_io_common::conditional_format_xml::{self as native, Element};
use serde::Serialize;

use crate::model::DocumentOfficeSourcePayload;

use super::default_style;

const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

/// The fixed directory command inherits only a customized Hyperlink font.
/// Color, underline, size and unrelated character properties stay separate.
#[derive(Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct DocumentTocFont {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_family: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub east_asia_font_family: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub east_asia_font_theme: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_hint: Option<String>,
}

/// Versioned source context; an unresolved declared style cannot become defaults.
#[derive(Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct DocumentTocStyleSource {
    pub version: u32,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hyperlink_style_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hyperlink_font: Option<DocumentTocFont>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub unresolved: Option<String>,
}

fn name(style: &Element) -> Option<&str> {
    style
        .children
        .iter()
        .find(|node| node.is(WORD, "name"))
        .and_then(|node| node.attribute_ns(WORD, "val"))
        .or_else(|| style.attribute_ns(WORD, "styleId"))
}

/// Validate only the selected style's inheritance. The existing Rust style
/// engine remains the sole resolver for actual values and theme font slots.
fn validate_chain(root: &Element, selected: &Element) -> Result<bool, String> {
    let mut current = selected;
    let mut seen = BTreeSet::new();
    let mut declares_font = false;
    loop {
        let id = current
            .attribute_ns(WORD, "styleId")
            .filter(|value| {
                !value.trim().is_empty()
                    && value.len() <= 1024
                    && !value.chars().any(char::is_control)
            })
            .ok_or("DOCX_TOC_STYLE_INVALID: missing or oversized character style ID")?;
        if !seen.insert(id) || seen.len() > 128 {
            return Err("DOCX_TOC_STYLE_INVALID: cyclic or excessive style inheritance".into());
        }
        let mut owners = root.children.iter().filter(|node| {
            node.is(WORD, "style") && node.attribute_ns(WORD, "styleId") == Some(id)
        });
        owners.next();
        if owners.next().is_some() {
            return Err("DOCX_TOC_STYLE_INVALID: duplicate inherited style ID".into());
        }
        for properties in current.children.iter().filter(|node| node.is(WORD, "rPr")) {
            for fonts in properties
                .children
                .iter()
                .filter(|node| node.is(WORD, "rFonts"))
            {
                declares_font |= [
                    "ascii",
                    "hAnsi",
                    "eastAsia",
                    "asciiTheme",
                    "hAnsiTheme",
                    "eastAsiaTheme",
                    "hint",
                ]
                .iter()
                .any(|slot| fonts.attribute_ns(WORD, slot).is_some());
            }
        }
        let mut parents = current
            .children
            .iter()
            .filter(|node| node.is(WORD, "basedOn"));
        let Some(parent) = parents.next() else {
            return Ok(declares_font);
        };
        if parents.next().is_some() {
            return Err("DOCX_TOC_STYLE_INVALID: duplicate style inheritance".into());
        }
        let id = parent
            .attribute_ns(WORD, "val")
            .filter(|value| {
                !value.trim().is_empty()
                    && value.len() <= 1024
                    && !value.chars().any(char::is_control)
            })
            .ok_or("DOCX_TOC_STYLE_INVALID: missing inherited style ID")?;
        current = root
            .children
            .iter()
            .find(|node| node.is(WORD, "style") && node.attribute_ns(WORD, "styleId") == Some(id))
            .ok_or("DOCX_TOC_STYLE_INVALID: unresolved inherited style ID")?;
    }
}

fn font_value(value: Option<&String>) -> Result<Option<String>, String> {
    value
        .map(|value| {
            if value.trim().is_empty() || value.len() > 4096 || value.chars().any(char::is_control)
            {
                Err("DOCX_TOC_STYLE_INVALID: invalid font control value".into())
            } else {
                Ok(value.clone())
            }
        })
        .transpose()
}

/// Read retained style/theme resources without reopening the native package.
/// The same canonical and bounded readers used by document defaults are reused.
pub(crate) fn read_document_toc_style_source(
    source: Option<&DocumentOfficeSourcePayload>,
    sheet: &ParsedStyleSheet,
) -> Result<Option<DocumentTocStyleSource>, String> {
    if let Some(error) = source.and_then(|source| source.resource_errors.first()) {
        return Err(error.clone());
    }
    let Some(part) = source.and_then(|source| source.styles.as_ref()) else {
        return Ok(None);
    };
    let xml = default_style::canonical_resource(&part.xml, "w:styles")?;
    let root = native::parse(&xml)?;
    let selected = root.children.iter().find(|node| {
        node.is(WORD, "style")
            && node.attribute_ns(WORD, "type") == Some("character")
            && name(node).is_some_and(|name| name.eq_ignore_ascii_case("hyperlink"))
    });
    let Some(selected) = selected else {
        return Ok(Some(DocumentTocStyleSource {
            version: 1,
            ..Default::default()
        }));
    };
    let declares_font = validate_chain(&root, selected)?;
    let id = selected
        .attribute_ns(WORD, "styleId")
        .ok_or("DOCX_TOC_STYLE_INVALID: missing selected style ID")?;
    let style = sheet.run_style_by_id.get(id);
    if declares_font && style.is_none() {
        return Err("DOCX_TOC_STYLE_INVALID: declared character font was not resolved".into());
    }
    let font = style
        .map(|style| -> Result<DocumentTocFont, String> {
            Ok(DocumentTocFont {
                font_family: font_value(
                    style
                        .resolved_font_family_ascii
                        .as_ref()
                        .or(style.font_family_ascii.as_ref())
                        .or(style.resolved_font_family_h_ansi.as_ref())
                        .or(style.font_family_h_ansi.as_ref())
                        .or(style.font_family.as_ref()),
                )?,
                east_asia_font_family: font_value(
                    style
                        .resolved_font_family_east_asia
                        .as_ref()
                        .or(style.font_family_east_asia.as_ref()),
                )?,
                east_asia_font_theme: font_value(style.font_theme_east_asia.as_ref())?,
                font_hint: font_value(style.font_hint.as_ref())?,
            })
        })
        .transpose()?
        .filter(|font| {
            font.font_family.is_some()
                || font.east_asia_font_family.is_some()
                || font.east_asia_font_theme.is_some()
                || font.font_hint.is_some()
        });
    Ok(Some(DocumentTocStyleSource {
        version: 1,
        hyperlink_style_id: Some(id.to_owned()),
        hyperlink_font: font,
        unresolved: None,
    }))
}

#[cfg(test)]
#[path = "document_toc_style_source_tests.rs"]
mod tests;
