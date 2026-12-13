//! Apply public paragraph tab declarations to the current Word paragraph properties.

use std::collections::BTreeMap;

use serde_json::Value;

use super::source_xml::{self, Content, Element};
use super::{TWIPS_PER_PIXEL, get};
use crate::{ExportError, ExportWarning};

const DEFAULT_WARNING: &str = "DOCX_PARAGRAPH_DEFAULT_TAB_UNMAPPED";

fn invalid(detail: &str) -> ExportError {
    ExportError::invalid(format!("DOCX_PARAGRAPH_TABS_INVALID: {detail}"))
}

/// A direct null clears a tab inherited from a resolved character style.
pub(super) fn positioned(run: &Value) -> Option<&Value> {
    let meta = get(run, "metadata");
    get(meta, "univerTextStyle").get("positionedTab").or_else(|| {
        let resolution = get(meta, "univerTextStyleResolution");
        if resolution.get("version")?.as_u64()? != 1 { return None; }
        resolution.get("inherited")?.get("positionedTab")
    }).filter(|tab| !tab.is_null())
}

pub(super) fn run_tab(run: &Value) -> Result<String, ExportError> {
    let Some(tab) = positioned(run) else { return Ok("<w:tab/>".into()); };
    let alignment = match tab.get("alignment").and_then(Value::as_u64) {
        Some(0 | 1) => "left",
        Some(2) => "center",
        Some(3) => "right",
        _ => return Err(invalid("invalid positioned tab alignment")),
    };
    let relative = tab.get("relativeTo").and_then(Value::as_str)
        .filter(|reference| matches!(*reference, "margin" | "indent"))
        .ok_or_else(|| invalid("invalid positioned tab reference"))?;
    let leader = match tab.get("leader") {
        None => "none",
        Some(value) => match value.as_u64() {
            Some(0 | 1) => "none",
            Some(2) => "dot",
            Some(3) => "hyphen",
            Some(4) => "underscore",
            Some(6) => "middleDot",
            _ => return Err(invalid("unsupported positioned tab leader")),
        },
    };
    Ok(format!(r#"<w:ptab w:alignment="{alignment}" w:relativeTo="{relative}" w:leader="{leader}"/>"#))
}

pub(super) fn supported_positioned_source(node: &Element) -> bool {
    node.namespace == source_xml::WORD_NAMESPACE && node.local == "ptab" && node.content.is_empty()
        && node.attributes.iter().all(|attr| attr.name == "xmlns" || attr.name.starts_with("xmlns:")
            || attr.namespace == source_xml::WORD_NAMESPACE
                && matches!(attr.local.as_str(), "alignment" | "relativeTo" | "leader"))
        && matches!(node.attribute("alignment"), Some("left" | "center" | "right"))
        && matches!(node.attribute("relativeTo"), Some("indent" | "margin"))
        && matches!(node.attribute("leader"), Some("none" | "dot" | "hyphen" | "underscore" | "middleDot"))
}

/// Follow the same source precedence as the Docs layout context. A paragraph
/// override cannot become the document-wide setting for unrelated paragraphs.
pub(super) fn document_settings(model: &Value) -> Result<String, ExportError> {
    let metadata = get(model, "metadata");
    let source = get(metadata, "source");
    let native = source.get("defaultTabStopTwips").filter(|v| !v.is_null())
        .or_else(|| get(source, "metadata").get("defaultTabStopTwips"));
    let twips = if let Some(value) = native {
        value.as_i64().filter(|n| (1..=31680).contains(n))
            .ok_or_else(|| invalid("document default must be 1..31680 twips"))?
    } else {
        let style = metadata.get("documentStyle").filter(|v| !v.is_null())
            .unwrap_or_else(|| get(source, "documentStyle"));
        let Some(raw) = style.get("defaultTabStop") else { return Ok(String::new()); };
        let pixels = raw.as_f64().filter(|n| n.is_finite() && *n > 0.0 && *n <= 31680.0 / TWIPS_PER_PIXEL)
            .ok_or_else(|| invalid("document default outside Word range"))?;
        let value = (pixels * TWIPS_PER_PIXEL).round() as i64;
        if value < 1 { return Err(invalid("document default rounds to zero twips")); }
        value
    };
    Ok(format!("<w:defaultTabStop w:val=\"{twips}\"/>"))
}

const TAB_NS: &str = "urn:office-studio:paragraph-tabs:1";
const MC_NS: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

fn bind_prefix(root: &mut Element, preferred: &str, uri: &str) -> String {
    let mut prefix = preferred.to_owned();
    loop {
        let name = format!("xmlns:{prefix}");
        match root.attributes.iter().find(|attribute| attribute.name == name) {
            Some(binding) if binding.value == uri => return prefix,
            Some(_) => prefix.push('_'),
            None => {
                root.attributes.push(source_xml::Attribute {
                    name, local: prefix.clone(), namespace: source_xml::XMLNS_NAMESPACE.into(),
                    value: uri.into(),
                });
                return prefix;
            }
        }
    }
}

/// Word has no paragraph-local automatic interval or fixed ordinal flag.
/// Store only these two values, independently of the editable native tab list.
fn paragraph_settings(
    xml: String,
    authored: Option<&Value>,
    inherited: Option<&Value>,
    warnings: &mut Vec<ExportWarning>,
) -> Result<String, ExportError> {
    let setting = |key: &str| [authored, inherited].into_iter().flatten()
        .find_map(|style| style.get(key).filter(|value| !value.is_null()));
    let step = setting("defaultTabStop").map(|value| {
        value.as_f64().filter(|n| n.is_finite() && *n >= 0.0)
            .ok_or_else(|| invalid("invalid paragraph default interval"))
    }).transpose()?;
    let fixed = setting("fixedTabStops").map(|value| {
        value.as_u64().filter(|n| *n <= 1)
            .ok_or_else(|| invalid("invalid fixed tab flag"))
    }).transpose()?;
    let active = step.is_some() || fixed.is_some();
    if !active && !xml.contains(TAB_NS) { return Ok(xml); }
    let mut root = if xml.is_empty() { Element::word("pPr") } else {
        source_xml::parse_xml(&xml, false).map_err(ExportError::invalid)?
    };
    if !root.is_word("pPr") { return Err(invalid("invalid paragraph property owner")); }
    root.attributes.retain(|attr| attr.namespace != TAB_NS
        || !matches!(attr.local.as_str(), "defaultTabStop" | "fixedTabStops"));
    if active {
        let prefix = bind_prefix(&mut root, "ovpt", TAB_NS);
        if let Some(attr) = root.attributes.iter_mut().find(|attr| attr.namespace == MC_NS && attr.local == "Ignorable") {
            if !attr.value.split_whitespace().any(|value| value == prefix) {
                attr.value.push(' ');
                attr.value.push_str(&prefix);
            }
        } else {
            let mc = bind_prefix(&mut root, "mc", MC_NS);
            root.attributes.push(source_xml::Attribute {
                name: format!("{mc}:Ignorable"), namespace: MC_NS.into(),
                local: "Ignorable".into(), value: prefix.clone(),
            });
        }
        for (local, value) in [("defaultTabStop", step.map(|v| v.to_string())),
                               ("fixedTabStops", fixed.map(|v| v.to_string()))] {
            if let Some(value) = value {
                root.attributes.push(source_xml::Attribute {
                    name: format!("{prefix}:{local}"), namespace: TAB_NS.into(), local: local.into(), value,
                });
            }
        }
        if !warnings.iter().any(|warning| warning.code == DEFAULT_WARNING) {
            warnings.push(ExportWarning::new(DEFAULT_WARNING,
                "Paragraph-specific automatic spacing and fixed tab behavior use an ignorable Office Studio extension. Other editors may use document defaults."));
        }
    }
    source_xml::validate_namespace_bindings(&root,
        &BTreeMap::from([("w".into(), source_xml::WORD_NAMESPACE.into())]))
        .map_err(ExportError::invalid)?;
    Ok(root.render(None))
}

pub(super) fn properties(
    xml: String,
    block: &Value,
    warnings: &mut Vec<ExportWarning>,
) -> Result<String, ExportError> {
    let metadata = get(block, "metadata");
    let source = get(metadata, "univerBodyParagraphSource");
    let resolution = get(metadata, "univerParagraphPaginationResolution");
    let authored = (get(source, "version").as_u64() == Some(1))
        .then(|| get(get(source, "paragraph"), "paragraphStyle"));
    let detached = get(metadata, "documentParagraphStyleIdentity")
        .as_str()
        .is_some_and(|id| id.starts_with("named:"));
    let inherited = (get(resolution, "version").as_u64() == Some(1) && !detached)
        .then(|| get(resolution, "inherited"));
    let xml = paragraph_settings(xml, authored, inherited, warnings)?;

    let toc = get(metadata, "documentToc");
    if get(toc, "role").as_str() == Some("entry")
        && get(
            get(toc, "numberingTabContext"),
            "resolvedParagraphFormatting",
        )
        .as_bool()
            == Some(true)
    {
        return Ok(xml);
    }

    let mut declarations = BTreeMap::new();
    for style in [inherited, authored].into_iter().flatten() {
        let Some(raw) = style.get("tabStops") else {
            continue;
        };
        if raw.is_null() {
            continue;
        }
        let stops = raw
            .as_array()
            .ok_or_else(|| invalid("expected a tab stop list"))?;
        if stops.len() > 16_384 {
            return Err(invalid("tab stop count exceeds the native paragraph limit"));
        }
        for stop in stops {
            let offset = get(stop, "offset")
                .as_f64()
                .ok_or_else(|| invalid("a stop has no offset"))?;
            let twips = (offset * TWIPS_PER_PIXEL).round();
            if !twips.is_finite() || twips < f64::from(i32::MIN) || twips > f64::from(i32::MAX) {
                return Err(invalid("a stop exceeds the signed twip range"));
            }
            let position = twips as i64;
            if declarations
                .insert(position, (offset, stop))
                .is_some_and(|(previous, _)| previous != offset)
            {
                return Err(invalid(
                    "distinct stop offsets round to the same native twip",
                ));
            }
        }
    }
    if declarations.is_empty() {
        return Ok(xml);
    }
    if declarations.len() > 16_384 {
        return Err(invalid(
            "resolved tab stop count exceeds the native paragraph limit",
        ));
    }

    let mut replacements = BTreeMap::new();
    for (position, (_, stop)) in declarations {
        let clear = match stop.get("clear") {
            Some(value) => value
                .as_bool()
                .ok_or_else(|| invalid("a stop has an invalid clear flag"))?,
            None => false,
        };
        let (alignment, leader) = if clear {
            ("clear", "none")
        } else {
            let alignment = match get(stop, "alignment").as_u64() {
                Some(0 | 1) => "start",
                Some(2) => "center",
                Some(3) => "end",
                _ => return Err(invalid("a stop has an invalid alignment")),
            };
            let leader = match stop.get("leader").map(Value::as_u64) {
                None | Some(Some(0 | 1)) => "none",
                Some(Some(2)) => "dot",
                Some(Some(3)) => "hyphen",
                Some(Some(4)) => "underscore",
                Some(Some(5)) => "heavy",
                Some(Some(6)) => "middleDot",
                _ => return Err(invalid("a stop has an invalid leader")),
            };
            (alignment, leader)
        };
        replacements.insert(position, (alignment, leader));
    }
    let mut root = source_xml::parse_xml(&xml, false).map_err(ExportError::invalid)?;
    overlay(&mut root, replacements).map_err(invalid)?;
    source_xml::validate_namespace_bindings(
        &root,
        &BTreeMap::from([("w".into(), source_xml::WORD_NAMESPACE.into())]),
    )
    .map_err(ExportError::invalid)?;
    Ok(root.render(None))
}

/// Merge current Word tab positions, leaving foreign children and revision properties intact.
pub(super) fn overlay(
    root: &mut Element,
    replacements: BTreeMap<i64, (&str, &str)>,
) -> Result<(), &'static str> {
    if !root.is_word("pPr") {
        return Err("invalid paragraph property root");
    }
    if root.children().filter(|node| node.is_word("tabs")).count() > 1 {
        return Err("paragraph properties contain duplicate tab lists");
    }
    let mut tabs = root
        .child("tabs")
        .cloned()
        .unwrap_or_else(|| Element::word("tabs"));
    root.content
        .retain(|node| !matches!(node, Content::Element(node) if node.is_word("tabs")));
    let mut positions = BTreeMap::<i64, Option<usize>>::new();
    for (index, child) in tabs.content.iter().enumerate() {
        if let Content::Element(child) = child
            && let Some(position) = stop_position(child)
        {
            positions
                .entry(position)
                .and_modify(|slot| *slot = None)
                .or_insert(Some(index));
        }
    }
    for (position, (alignment, leader)) in replacements {
        let stop = match positions.get(&position) {
            Some(Some(index)) => &mut tabs.content[*index],
            Some(None) => return Err("a native destination has duplicate tab stops"),
            None => {
                tabs.content.push(Content::Element(Element::word("tab")));
                tabs.content
                    .last_mut()
                    .ok_or("a native tab stop could not be inserted")?
            }
        };
        let Content::Element(stop) = stop else {
            return Err("invalid native tab slot");
        };
        stop.set_word_attribute("val", alignment);
        stop.set_word_attribute("pos", position.to_string());
        stop.set_word_attribute("leader", leader);
    }
    sort_native_stops(&mut tabs);
    let later = [
        "suppressAutoHyphens",
        "kinsoku",
        "wordWrap",
        "overflowPunct",
        "topLinePunct",
        "autoSpaceDE",
        "autoSpaceDN",
        "bidi",
        "adjustRightInd",
        "snapToGrid",
        "spacing",
        "ind",
        "contextualSpacing",
        "mirrorIndents",
        "suppressOverlap",
        "jc",
        "textDirection",
        "textAlignment",
        "textboxTightWrap",
        "outlineLvl",
        "divId",
        "cnfStyle",
        "rPr",
        "sectPr",
        "pPrChange",
    ];
    let index = root
        .content
        .iter()
        .position(|node| match node {
            Content::Element(node) => {
                node.namespace == source_xml::WORD_NAMESPACE && later.contains(&node.local.as_str())
            }
            _ => false,
        })
        .unwrap_or(root.content.len());
    root.content.insert(index, Content::Element(tabs));
    Ok(())
}

fn stop_position(node: &Element) -> Option<i64> {
    node.is_word("tab").then_some(())?;
    node.attribute("pos")?.parse().ok()
}

/// Reorder known tab slots while retaining foreign nodes at their original slots.
fn sort_native_stops(tabs: &mut Element) {
    let mut slots = Vec::new();
    let mut stops = Vec::new();
    for (index, node) in tabs.content.iter().enumerate() {
        if let Content::Element(node) = node
            && let Some(position) = stop_position(node)
        {
            slots.push(index);
            stops.push((position, node.clone()));
        }
    }
    stops.sort_by_key(|(position, _)| *position);
    for (index, (_, stop)) in slots.into_iter().zip(stops) {
        tabs.content[index] = Content::Element(stop);
    }
}

#[cfg(test)]
#[path = "docx_paragraph_tabs_tests.rs"]
mod tests;
