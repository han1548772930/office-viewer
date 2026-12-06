//! Write Word floating-table positioning and retain unmodeled attributes on edits.

use std::fmt::Write;

use serde_json::Value;

use super::boolean;
use super::enum_value;
use super::get;
use super::number;
use super::pixels;
use super::source_xml::Element;
use crate::ExportError;

pub(super) fn write(position: &Value) -> Result<(String, String, bool), ExportError> {
    let distances = get(position, "distances");
    if !position.is_object() || !distances.is_object() {
        return Err(ExportError::invalid(
            "DOCX floating table positioning is invalid",
        ));
    }
    let mut xml = String::from("<w:tblpPr");
    for (name, attribute) in [
        ("top", "topFromText"),
        ("right", "rightFromText"),
        ("bottom", "bottomFromText"),
        ("left", "leftFromText"),
    ] {
        let value = number(distances, name, false)?
            .filter(|value| *value >= 0.0)
            .ok_or_else(|| ExportError::invalid("DOCX table text distance is invalid"))?;
        write!(&mut xml, " w:{attribute}=\"{}\"", pixels(value))
            .map_err(|_| ExportError::invalid("DOCX table geometry could not be rendered"))?;
    }
    for (key, anchor_name, spec_name, offset_name, alignments) in [
        (
            "horizontal",
            "horzAnchor",
            "tblpXSpec",
            "tblpX",
            ["left", "center", "right", "inside", "outside"],
        ),
        (
            "vertical",
            "vertAnchor",
            "tblpYSpec",
            "tblpY",
            ["top", "center", "bottom", "inside", "outside"],
        ),
    ] {
        let axis = get(position, key);
        let anchor = enum_value(axis, "anchor", &["text", "margin", "page"], "")?;
        if anchor.is_empty() {
            return Err(ExportError::invalid(
                "DOCX floating table anchor is missing",
            ));
        }
        let align = enum_value(axis, "align", &alignments, "")?;
        let offset = number(axis, "offset", false)?;
        let append = |xml: &mut String, name, value: &str| {
            write!(xml, " w:{name}=\"{value}\"")
                .map_err(|_| ExportError::invalid("DOCX table geometry could not be rendered"))
        };
        append(&mut xml, anchor_name, anchor)?;
        match (align, offset) {
            ("", Some(offset)) => append(&mut xml, offset_name, &pixels(offset).to_string())?,
            (align, None) if !align.is_empty() => append(&mut xml, spec_name, align)?,
            _ => {
                return Err(ExportError::invalid(
                    "DOCX floating table position is ambiguous",
                ));
            }
        }
    }
    xml.push_str("/>");
    let allow_overlap = boolean(position, "allowOverlap", true)?;
    let overlap = if allow_overlap { "overlap" } else { "never" };
    Ok((
        xml,
        format!("<w:tblOverlap w:val=\"{overlap}\"/>"),
        allow_overlap,
    ))
}

pub(super) fn preserve_unknown(original: &mut Element, replacement: &Element) {
    const GEOMETRY_ATTRIBUTES: [&str; 10] = [
        "topFromText",
        "rightFromText",
        "bottomFromText",
        "leftFromText",
        "horzAnchor",
        "vertAnchor",
        "tblpXSpec",
        "tblpYSpec",
        "tblpX",
        "tblpY",
    ];
    original.attributes.retain(|attribute| {
        attribute.namespace != original.namespace
            || !GEOMETRY_ATTRIBUTES.contains(&attribute.local.as_str())
    });
    original
        .attributes
        .extend(replacement.attributes.iter().cloned());
}
