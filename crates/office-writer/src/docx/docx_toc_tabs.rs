//! Carry actual Canvas directory tab destinations through the native DOCX writer.

use std::collections::{BTreeMap, BTreeSet};

use serde::Deserialize;
use serde_json::Value;

use super::source_xml::{Content, Element};
use super::{get, source_xml};
use crate::ExportError;

#[derive(Deserialize)]
struct Source {
    kind: String,
    id: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct Tab {
    offset: usize,
    position_px: f64,
    alignment: String,
    leader: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct Entry {
    paragraph_id: String,
    toc_id: String,
    runs: Value,
    style: Value,
    stops: Vec<Tab>,
}

#[derive(Deserialize)]
struct Packet {
    version: u32,
    source: Source,
    entries: Vec<Entry>,
}

#[derive(Default)]
pub(super) struct Metrics {
    entries: BTreeMap<String, Entry>,
    used: BTreeSet<String>,
}

fn error(message: &str) -> ExportError {
    ExportError::invalid(format!("DOCX_TOC_TAB_METRICS_INVALID: {message}"))
}

impl Metrics {
    pub(super) fn new(model: &Value) -> Result<Self, ExportError> {
        let Some(raw) = model.get("officeDocumentTocTabMetrics") else {
            return Ok(Self::default());
        };
        let packet: Packet = serde_json::from_value(raw.clone()).map_err(|detail| {
            error(&format!(
                "the typed directory tab packet is invalid: {detail}"
            ))
        })?;
        if packet.version != 1
            || packet.source.kind != "canvas2d"
            || packet.source.id.trim().is_empty()
            || packet.source.id.len() > 8192
            || packet.entries.len() > 100_000
        {
            return Err(error("the directory tab packet context is invalid"));
        }
        let mut result = Self::default();
        let mut total_stops = 0usize;
        for entry in packet.entries {
            if entry.paragraph_id.trim().is_empty()
                || entry.toc_id.trim().is_empty()
                || !entry.runs.is_array()
                || !entry.style.is_object()
                || entry.stops.is_empty()
                || entry.stops.len() > 16_384
            {
                return Err(error("the directory tab entry is invalid"));
            }
            total_stops = total_stops
                .checked_add(entry.stops.len())
                .ok_or_else(|| error("the directory tab count overflowed"))?;
            if total_stops > 1_000_000 {
                return Err(error("the directory tab count exceeds its budget"));
            }
            let id = entry.paragraph_id.clone();
            if result.entries.insert(id, entry).is_some() {
                return Err(error(
                    "the directory paragraph has duplicate measurement owners",
                ));
            }
        }
        Ok(result)
    }

    pub(super) fn properties(&mut self, xml: String, block: &Value) -> Result<String, ExportError> {
        let id = get(block, "id").as_str().unwrap_or_default();
        let Some(entry) = self.entries.get(id) else {
            return Ok(xml);
        };
        let metadata = get(get(block, "metadata"), "documentToc");
        if get(metadata, "role").as_str() != Some("entry")
            || get(metadata, "id").as_str() != Some(entry.toc_id.as_str())
            || get(block, "runs") != &entry.runs
            || get(block, "style") != &entry.style
        {
            return Err(error(
                "directory measurements belong to a retired paragraph",
            ));
        }
        let mut text = String::new();
        if let Some(runs) = entry.runs.as_array() {
            for run in runs {
                let value = get(run, "text")
                    .as_str()
                    .ok_or_else(|| error("a directory run has no current text"))?;
                text.push_str(value);
            }
        }
        let units: Vec<u16> = text.encode_utf16().collect();
        let mut offsets = BTreeSet::new();
        let mut generated = BTreeMap::<i64, (&str, &str)>::new();
        for stop in &entry.stops {
            if units.get(stop.offset).copied() != Some(u16::from(b'\t'))
                || !offsets.insert(stop.offset)
                || !stop.position_px.is_finite()
                || stop.position_px < 0.0
                || stop.position_px * 15.0 > f64::from(i32::MAX)
                || !matches!(
                    stop.alignment.as_str(),
                    "left" | "center" | "right" | "decimal"
                )
            {
                return Err(error("a directory tab destination is invalid"));
            }
            let leader = match stop.leader.as_str() {
                "none" => "none",
                "dots" => "dot",
                "dashes" => "hyphen",
                "underline" => "underscore",
                "middleDots" => "middleDot",
                _ => return Err(error("a directory tab leader is unsupported")),
            };
            let position = (stop.position_px * 15.0).round() as i64;
            let value = (stop.alignment.as_str(), leader);
            if let Some(previous) = generated.insert(position, value) {
                if previous != value {
                    return Err(error(
                        "directory destinations collide at native twip precision",
                    ));
                }
            }
        }
        if units
            .iter()
            .enumerate()
            .any(|(offset, unit)| *unit == u16::from(b'\t') && !offsets.contains(&offset))
        {
            return Err(error("directory measurements omit a current text tab"));
        }
        let mut root = source_xml::parse_xml(&xml, false).map_err(ExportError::invalid)?;
        if !root.is_word("pPr") {
            return Err(error("directory paragraph properties have an invalid root"));
        }
        if root.children().filter(|node| node.is_word("tabs")).count() > 1 {
            return Err(error(
                "directory paragraph properties contain duplicate tab owners",
            ));
        }
        let mut tabs = root
            .child("tabs")
            .cloned()
            .unwrap_or_else(|| Element::word("tabs"));
        root.content
            .retain(|node| !matches!(node, Content::Element(node) if node.is_word("tabs")));
        for (position, (alignment, leader)) in generated {
            if tabs
                .children()
                .filter(|node| {
                    node.is_word("tab")
                        && node
                            .attribute("pos")
                            .and_then(|value| value.parse::<i64>().ok())
                            == Some(position)
                })
                .count()
                > 1
            {
                return Err(error(
                    "a native directory destination has duplicate tab owners",
                ));
            }
            let mut stop = tabs
                .children()
                .find(|node| {
                    node.is_word("tab")
                        && node
                            .attribute("pos")
                            .and_then(|value| value.parse::<i64>().ok())
                            == Some(position)
                })
                .cloned()
                .unwrap_or_else(|| Element::word("tab"));
            tabs.content.retain(|node| {
                !matches!(node, Content::Element(node) if node.is_word("tab")
                    && node.attribute("pos").and_then(|value| value.parse::<i64>().ok())
                        == Some(position))
            });
            stop.set_word_attribute("val", alignment);
            stop.set_word_attribute("pos", position.to_string());
            stop.set_word_attribute("leader", leader);
            tabs.content.push(Content::Element(stop));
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
            .position(|node| {
                matches!(node, Content::Element(node)
                    if node.namespace == source_xml::WORD_NAMESPACE
                        && later.contains(&node.local.as_str()))
            })
            .unwrap_or(root.content.len());
        root.content.insert(index, Content::Element(tabs));
        source_xml::validate_namespace_bindings(
            &root,
            &BTreeMap::from([("w".into(), source_xml::WORD_NAMESPACE.into())]),
        )
        .map_err(ExportError::invalid)?;
        self.used.insert(id.to_owned());
        Ok(root.render(None))
    }

    pub(super) fn finish(&self) -> Result<(), ExportError> {
        if let Some(id) = self.entries.keys().find(|id| !self.used.contains(*id)) {
            return Err(error(&format!(
                "directory measurement owner was not written: {id}"
            )));
        }
        Ok(())
    }
}

/// Reorder known tab slots while retaining foreign nodes at their original slots.
fn sort_native_stops(tabs: &mut Element) {
    let mut slots = Vec::new();
    let mut stops = Vec::new();
    for (index, node) in tabs.content.iter().enumerate() {
        let Content::Element(node) = node else {
            continue;
        };
        if !node.is_word("tab") {
            continue;
        }
        let Some(position) = node
            .attribute("pos")
            .and_then(|value| value.parse::<i64>().ok())
        else {
            continue;
        };
        slots.push(index);
        stops.push((position, node.clone()));
    }
    stops.sort_by_key(|(position, _)| *position);
    for (index, (_, stop)) in slots.into_iter().zip(stops) {
        tabs.content[index] = Content::Element(stop);
    }
}

#[cfg(test)]
#[path = "docx_toc_tabs_tests.rs"]
mod tests;
