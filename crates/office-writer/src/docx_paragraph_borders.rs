//! Overlay authored public paragraph borders on the retained native pPr.

use serde_json::Value;

use super::source_xml::{self, Content, Element, WORD_NAMESPACE};
use crate::ExportError;

const EDGES: [(&str, &str); 5] = [
    ("borderTop", "top"),
    ("borderLeft", "left"),
    ("borderBottom", "bottom"),
    ("borderRight", "right"),
    ("borderBetween", "between"),
];

fn value_number(value: Option<&Value>, fallback: f64) -> Result<f64, ExportError> {
    let Some(value) = value else {
        return Ok(fallback);
    };
    value
        .as_f64()
        .or_else(|| value.get("v").and_then(Value::as_f64))
        .filter(|value| value.is_finite())
        .ok_or_else(|| {
            ExportError::invalid("DOCX_PARAGRAPH_BORDER_INVALID: invalid numeric property")
        })
}

fn color(value: Option<&Value>) -> Result<String, ExportError> {
    let Some(value) = value else {
        return Ok("auto".into());
    };
    if value
        .get("auto")
        .is_some_and(|value| value.as_bool() == Some(true) || value.as_u64() == Some(1))
    {
        return Ok("auto".into());
    }
    if value.as_str().is_none()
        && value
            .get("rgb")
            .and_then(Value::as_str)
            .filter(|color| !color.is_empty())
            .is_none()
    {
        if let Some(index) = value.get("th").and_then(Value::as_u64) {
            // Fixed Univer getColorStyle resolves public theme indices against Office.
            let palette = [
                "000000", "FFFFFF", "44546A", "E7E6E6", "4472C4", "ED7D31", "A5A5A5", "70AD47",
                "5B9BD5", "70AD47", "0563C1", "954F72",
            ];
            return palette
                .get(usize::try_from(index).unwrap_or(usize::MAX))
                .map(|color| (*color).to_owned())
                .ok_or_else(|| {
                    ExportError::invalid("DOCX_PARAGRAPH_BORDER_INVALID: unknown theme color")
                });
        }
    }
    let value = value
        .as_str()
        .or_else(|| value.get("rgb").and_then(Value::as_str))
        .ok_or_else(|| ExportError::invalid("DOCX_PARAGRAPH_BORDER_INVALID: invalid color"))?;
    if value
        .trim()
        .trim_start_matches('#')
        .eq_ignore_ascii_case("auto")
    {
        return Ok("auto".into());
    }
    if let Some(value) = value
        .strip_prefix('#')
        .filter(|value| value.len() == 3 && value.bytes().all(|byte| byte.is_ascii_hexdigit()))
    {
        return Ok(value
            .chars()
            .flat_map(|value| [value, value])
            .collect::<String>()
            .to_ascii_uppercase());
    }
    super::color(value.into()).ok_or_else(|| {
        ExportError::invalid("DOCX_PARAGRAPH_BORDER_INVALID: color must be an RGB or auto value")
    })
}

fn edge(
    value: &Value,
    prior: Option<&Element>,
    baseline: Option<&Value>,
) -> Result<Element, ExportError> {
    let mut result = prior.cloned().unwrap_or_else(|| Element::word("bottom"));
    if value.is_null() {
        result.set_word_attribute("val", "nil");
        return Ok(result);
    }
    let border = value.as_object().ok_or_else(|| {
        ExportError::invalid("DOCX_PARAGRAPH_BORDER_INVALID: paragraph border must be an object")
    })?;
    let width = value_number(border.get("width"), 1.0)?;
    let padding = value_number(border.get("padding"), 0.0)?;
    if !(0.0..=42.5).contains(&width) || !(0.0..=31.0 * 4.0 / 3.0).contains(&padding) {
        return Err(ExportError::invalid(
            "DOCX_PARAGRAPH_BORDER_INVALID: border size exceeds Word units",
        ));
    }
    let dash = value_number(border.get("dashStyle"), 1.0)?;
    if ![0.0, 1.0, 2.0, 3.0].contains(&dash) {
        return Err(ExportError::invalid(
            "DOCX_PARAGRAPH_BORDER_INVALID: unknown dash style",
        ));
    }
    let style = match border
        .get("nativeStyle")
        .or_else(|| border.get("style"))
        .and_then(Value::as_str)
    {
        Some("solid") => "single",
        Some("dot") => "dotted",
        Some("dash") => "dashed",
        Some(value)
            if !value.is_empty()
                && value.len() <= 64
                && value.bytes().all(|byte| byte.is_ascii_alphanumeric()) =>
        {
            value
        }
        Some(_) => {
            return Err(ExportError::invalid(
                "DOCX_PARAGRAPH_BORDER_INVALID: invalid line style",
            ));
        }
        None => match dash {
            0.0 | 1.0 => "single",
            2.0 => "dotted",
            3.0 => "dashed",
            _ => {
                return Err(ExportError::invalid(
                    "DOCX_PARAGRAPH_BORDER_INVALID: unknown dash style",
                ));
            }
        },
    };
    result.set_word_attribute("val", if width == 0.0 { "nil" } else { style });
    result.set_word_attribute("sz", (width * 6.0).round().max(1.0).to_string());
    result.set_word_attribute("space", (padding * 0.75).round().to_string());
    let next_color = color(border.get("color"))?;
    let baseline_color = baseline.and_then(|value| value.get("color"));
    if color(baseline_color).ok().as_deref() != Some(next_color.as_str())
        || border
            .get("color")
            .is_some_and(|value| value.get("th").is_some())
            && border.get("color") != baseline_color
    {
        result.attributes.retain(|attribute| {
            !(attribute.namespace == WORD_NAMESPACE
                && matches!(
                    attribute.local.as_str(),
                    "themeColor" | "themeTint" | "themeShade"
                ))
        });
    }
    result.set_word_attribute("color", next_color);
    Ok(result)
}

/// Native source remains authoritative when the public projection is unchanged.
/// Only explicitly authored edges replace their same-name native children.
pub(super) fn properties(xml: &str, block: &Value) -> Result<String, ExportError> {
    let metadata = &block["metadata"];
    let source = &metadata["univerBodyParagraphSource"];
    let public = source
        .get("paragraph")
        .unwrap_or(source)
        .get("paragraphStyle");
    let inherited = metadata
        .get("univerParagraphPaginationResolution")
        .and_then(|value| value.get("inherited"));
    let baseline = metadata
        .get("documentParagraphBorderSource")
        .filter(|value| value["version"] == 1)
        .and_then(|value| value.get("borders"));
    let retained = metadata.get("source").is_some_and(|value| {
        value.get("sourceFormat").is_some() || value["details"].get("sourceFormat").is_some()
    });
    let divider = block["type"] == "divider";
    let default = serde_json::json!({"width":1,"padding":5,"color":"#CDD0D8","style":"solid"});
    let mut updates = Vec::new();
    for (field, name) in EDGES {
        let current = if divider && field == "borderBottom" {
            Some(
                metadata
                    .get("documentDividerBorder")
                    .or_else(|| public.and_then(|value| value.get(field)))
                    .or_else(|| inherited.and_then(|value| value.get(field)))
                    .unwrap_or(&default),
            )
        } else {
            public
                .and_then(|value| value.get(field))
                .or_else(|| inherited.and_then(|value| value.get(field)))
        };
        if let Some(current) = current {
            if !divider && retained && baseline.and_then(|value| value.get(field)) == Some(current)
            {
                continue;
            }
            updates.push((name, current, baseline.and_then(|value| value.get(field))));
        }
    }
    if updates.is_empty() {
        return Ok(xml.into());
    }
    let mut properties = source_xml::parse_xml(xml, false).map_err(ExportError::invalid)?;
    if !properties.is_word("pPr") {
        return Err(ExportError::invalid(
            "DOCX paragraph properties root is invalid",
        ));
    }
    if properties
        .children()
        .filter(|child| child.is_word("pBdr"))
        .count()
        > 1
    {
        return Err(ExportError::invalid(
            "DOCX_PARAGRAPH_BORDER_DUPLICATE: multiple native border containers",
        ));
    }
    let mut borders = properties
        .child("pBdr")
        .cloned()
        .unwrap_or_else(|| Element::word("pBdr"));
    for (_, name) in EDGES {
        if borders
            .children()
            .filter(|child| child.is_word(name))
            .count()
            > 1
        {
            return Err(ExportError::invalid(
                "DOCX_PARAGRAPH_BORDER_DUPLICATE: repeated native border edge",
            ));
        }
    }
    for (name, current, baseline) in updates {
        let mut changed = edge(current, borders.child(name), baseline)?;
        changed.name = format!("w:{name}");
        changed.local = name.into();
        let existing = borders
            .content
            .iter()
            .position(|child| matches!(child, Content::Element(element) if element.is_word(name)));
        if let Some(index) = existing {
            borders.content[index] = Content::Element(changed);
        } else {
            borders.content.push(Content::Element(changed));
        }
    }
    properties
        .content
        .retain(|child| !matches!(child, Content::Element(element) if element.is_word("pBdr")));
    properties.content.push(Content::Element(borders));
    Ok(properties.render(None))
}

#[cfg(test)]
#[path = "docx_paragraph_borders_tests.rs"]
mod tests;
