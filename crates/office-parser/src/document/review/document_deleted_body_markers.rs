//! Recover a pure removed note-body symbol without treating it as deleted text.
use std::collections::BTreeMap;

use office_io_common::chart_xml::Node;
use office_io_common::document_content_controls::{word, word_attribute};
use office_io_common::document_note_source::{self, NOTE_EXTENSION_NAMESPACE};
use serde_json::{Value, json};

use crate::document_format_sidecar::{self, Element};
use crate::document_native_xml;

pub(super) fn read(
    raw: &Element,
    node: &Node,
    xml: &str,
    inherited: &BTreeMap<String, String>,
    kind: &str,
    expected_custom: Option<&str>,
) -> Result<Option<Value>, String> {
    if node.children.is_empty()
        || node.children.len() > 4096
        || !node.children.iter().all(|run| word(run, "r"))
    {
        return Ok(None);
    }
    let mut sources = Vec::new();
    let mut text = String::new();
    let mut identity: Option<String> = None;
    let mut automatic = None;
    for (raw, run) in raw.children.iter().zip(&node.children) {
        let namespaces = document_native_xml::scope(raw, inherited);
        let id = run
            .attribute_ns(NOTE_EXTENSION_NAMESPACE, "bodyMarkerIdHex")
            .map(document_note_source::decode_public_note_source_id)
            .transpose()?;
        if !sources.is_empty() && identity != id {
            return Ok(None);
        }
        identity = id;
        let properties = raw
            .children
            .iter()
            .zip(&run.children)
            .find(|(_, child)| word(child, "rPr"))
            .map(|(raw, _)| raw);
        let format = json!({ "version": 1,
            "propertiesXml": properties.map(|properties| &xml[properties.start..properties.end]).unwrap_or("<w:rPr/>"),
            "namespaces": properties.map(|properties| document_native_xml::scope(properties, &namespaces)).unwrap_or_else(|| namespaces.clone()) });
        let tag = if kind == "footnote" {
            "footnoteRef"
        } else {
            "endnoteRef"
        };
        let symbols = raw
            .children
            .iter()
            .zip(&run.children)
            .filter(|(_, child)| !word(child, "rPr"))
            .collect::<Vec<_>>();
        if let [(marker, child)] = symbols.as_slice() {
            if word(child, tag) && node.children.len() == 1 {
                automatic = Some(
                    json!({ "version": 1, "sourceXml": document_native_xml::complete_fragment(xml, marker, &document_native_xml::scope(marker, &namespaces))?,
                    "sourceFormat": format }),
                );
                break;
            }
        }
        let generated = run.attribute_ns(NOTE_EXTENSION_NAMESPACE, "bodyMarker") == Some("custom")
            && identity.is_some();
        // An external deleted custom marker must match the owning note's
        // actual custom reference text in addition to using its marker style.
        let canonical_style = expected_custom.is_some()
            && identity.is_none()
            && run
                .children
                .iter()
                .filter(|child| word(child, "rPr"))
                .flat_map(|properties| &properties.children)
                .any(|style| {
                    word(style, "rStyle")
                        && word_attribute(style, "val")
                            == Some(if kind == "footnote" {
                                "FootnoteReference"
                            } else {
                                "EndnoteReference"
                            })
                });
        if (!generated && !canonical_style)
            || symbols.is_empty()
            || symbols.iter().any(|(_, child)| {
                !word(child, "t") && !word(child, "delText") && !word(child, "sym")
            })
        {
            return Ok(None);
        }
        let fragment = document_native_xml::complete_fragment(xml, raw, &namespaces)?;
        let canonical = document_format_sidecar::canonical_resource(&fragment, "w:r")?
            .replace("<w:delText", "<w:t")
            .replace("</w:delText>", "</w:t>");
        text.extend(
            duke_pages::parse::parse_run_text_tokens(&canonical)
                .into_iter()
                .map(|token| token.text),
        );
        if text.encode_utf16().count() > 4096 {
            return Err("DOCX_REVISION_BOUNDARY: removed marker exceeds text budget".into());
        }
        sources.push(json!({ "sourceXml": canonical, "sourceFormat": format }));
    }
    if automatic.is_none() && identity.is_none() && expected_custom != Some(text.as_str()) {
        return Ok(None);
    }
    let source =
        automatic.unwrap_or_else(|| json!({ "version": 1, "text": text, "runs": sources }));
    Ok(Some(json!({ "id": identity, "source": source })))
}
