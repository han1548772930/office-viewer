//! Compare the observable native XML with resolved properties and resource IDs.

use std::collections::BTreeMap;

use super::markup;
use super::styles::{self, Properties, Styles};
use crate::conditional_format_xml::{Content, Element};
use crate::document_note_source;
use crate::document_table_source;
use crate::document_watermark;

const WORD: &str = document_watermark::WORD_NS;
const REL: &str = document_watermark::REL_NS;
const XML: &str = "http://www.w3.org/XML/1998/namespace";
const XMLNS: &str = "http://www.w3.org/2000/xmlns/";
const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
const WP14: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";

pub(crate) struct Context<'context> {
    pub(crate) relationships: &'context BTreeMap<String, String>,
    pub(crate) notes: &'context BTreeMap<(String, String), String>,
    pub(crate) styles: &'context Styles,
    pub(crate) page_borders: bool,
}

fn encode(output: &mut String, value: &str) {
    output.push_str(&format!("{}:{value}", value.len()));
}

fn word(node: &Element, name: &str) -> bool {
    node.is(WORD, name)
}

fn attribute<'node>(node: &'node Element, name: &str) -> Option<&'node str> {
    node.attribute_ns(WORD, name)
}

fn volatile_attribute(namespace: &str, local: &str) -> bool {
    namespace == XMLNS
        || namespace == MC && local == "Ignorable"
        || namespace == WORD
            && matches!(
                local,
                "rsidR" | "rsidRPr" | "rsidRDefault" | "rsidP" | "rsidDel" | "rsidSect" | "rsidTr"
            )
        || namespace == W14 && matches!(local, "paraId" | "textId")
        || namespace == WP14 && matches!(local, "anchorId" | "editId")
        || namespace == document_table_source::TABLE_SOURCE_NAMESPACE
            && matches!(local, "key" | "tableEnd")
        || namespace == document_note_source::NOTE_EXTENSION_NAMESPACE
            && matches!(
                local,
                "sourceIdHex"
                    | "bodyMarker"
                    | "bodyMarkerParagraph"
                    | "inheritedColumnsFromDocument"
                    | "columnCount"
            )
}

fn redundant_attribute(node: &Element, namespace: &str, local: &str, value: &str) -> bool {
    if namespace == XML
        && local == "space"
        && node.namespace == WORD
        && matches!(node.name.as_str(), "t" | "instrText" | "delText")
    {
        return matches!(value, "preserve" | "default") && node.text.trim() == node.text;
    }
    if namespace != WORD {
        return false;
    }
    if word(node, "fldChar") || word(node, "fldSimple") {
        // Fields.Update clears the stale-cache flag. Instruction and result
        // content still participate in the complete native comparison below.
        // An omitted lock is false; a true lock must remain author evidence.
        return local == "dirty" && matches!(value, "0" | "1" | "true" | "false" | "on" | "off")
            || local == "fldLock" && matches!(value, "0" | "false" | "off");
    }
    if word(node, "cols") {
        return matches!(
            (local, value),
            ("equalWidth", "1" | "true" | "on") | ("num", "1") | ("sep", "0" | "false" | "off")
        );
    }
    word(node, "br") && matches!((local, value), ("type", "textWrapping") | ("clear", "none"))
}

fn settings_cache(node: &Element, context: &Context<'_>) -> bool {
    if node.namespace == WORD {
        return node.name == "zoom" && markup::plain_leaf(node, &["val", "percent"])
            || node.name == "proofState" && markup::plain_leaf(node, &["spelling", "grammar"])
            || node.name == "rsids"
                && markup::unknown_frame(node, &["rsidRoot", "rsid"], &[]).is_empty()
                && node.children.iter().all(|node| {
                    node.namespace == WORD
                        && matches!(node.name.as_str(), "rsidRoot" | "rsid")
                        && markup::plain_leaf(node, &["val"])
                })
            || matches!(
                node.name.as_str(),
                "bordersDoNotSurroundHeader" | "bordersDoNotSurroundFooter"
            ) && !context.page_borders
                && markup::plain_leaf(node, &[]);
    }
    matches!(
        node.namespace.as_str(),
        W14 | "http://schemas.microsoft.com/office/word/2012/wordml"
    ) && node.name == "docId"
        && node.children.is_empty()
        && node.text.trim().is_empty()
        && node
            .content
            .iter()
            .all(|item| matches!(item, Content::Text(_)))
        && node.attrs.iter().all(|(name, _)| {
            let namespace = node
                .attribute_namespaces
                .get(name)
                .map_or("", String::as_str);
            namespace == XMLNS
                || namespace == node.namespace && name.rsplit(':').next() == Some("val")
        })
}

fn cache(node: &Element, parent: &Element, context: &Context<'_>) -> bool {
    word(node, "lastRenderedPageBreak") && markup::plain_leaf(node, &[])
        || word(node, "proofErr")
            && markup::plain_leaf(node, &["type"])
            && matches!(
                attribute(node, "type"),
                Some("spellStart" | "spellEnd" | "gramStart" | "gramEnd")
            )
        || word(parent, "settings") && settings_cache(node, context)
}

fn metadata_container(node: &Element) -> bool {
    node.namespace == WORD
        && matches!(
            node.name.as_str(),
            "sectPr"
                | "settings"
                | "footnotePr"
                | "endnotePr"
                | "tcPr"
                | "trPr"
                | "tblPr"
                | "tblBorders"
                | "tcBorders"
                | "tblCellMar"
                | "tcMar"
                | "sdtPr"
        )
}

fn empty_default_property(node: &Element, parent: &Element) -> bool {
    word(node, "vAlign")
        && attribute(node, "val") == Some("top")
        && markup::plain_leaf(node, &["val"])
        || word(node, "tblInd")
            && markup::plain_leaf(node, &["w", "type"])
            && attribute(node, "w") == Some("0")
            && attribute(node, "type") == Some("dxa")
        || word(parent, "sectPr")
            && word(node, "type")
            && attribute(node, "val") == Some("nextPage")
            && markup::plain_leaf(node, &["val"])
        || word(parent, "sdt") && word(node, "sdtEndPr") && markup::plain_leaf(node, &[])
}

fn note_kind(node: &Element) -> Option<&str> {
    if node.namespace != WORD {
        return None;
    }
    match node.name.as_str() {
        "footnote" | "footnoteReference" => Some("footnote"),
        "endnote" | "endnoteReference" => Some("endnote"),
        _ => None,
    }
}

fn normalized_attributes(
    node: &Element,
    context: &Context<'_>,
) -> Result<BTreeMap<(String, String), String>, String> {
    let mut result = BTreeMap::new();
    for (qualified, value) in &node.attrs {
        let namespace = node
            .attribute_namespaces
            .get(qualified)
            .map(String::as_str)
            .unwrap_or("");
        let local = qualified.rsplit(':').next().unwrap_or(qualified);
        if volatile_attribute(namespace, local)
            || redundant_attribute(node, namespace, local, value)
        {
            continue;
        }
        let value = if namespace == REL && matches!(local, "id" | "embed" | "link") {
            context.relationships.get(value).cloned().ok_or_else(|| {
                format!("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: dangling relationship {value}")
            })?
        } else if namespace == WORD && local == "id" && note_kind(node).is_some() {
            let kind = note_kind(node).expect("the note vocabulary was checked");
            context
                .notes
                .get(&(kind.into(), value.clone()))
                .cloned()
                .ok_or_else(|| {
                    format!(
                        "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: dangling {kind} identity {value}"
                    )
                })?
        } else if namespace == WORD
            && local == "val"
            && matches!(node.name.as_str(), "pStyle" | "rStyle" | "tblStyle")
        {
            context.styles.identity(value)?
        } else {
            value.clone()
        };
        result.insert((namespace.into(), local.into()), value);
    }
    if word(node, "tblLook") {
        if let Some(raw) = attribute(node, "val") {
            let bits = u16::from_str_radix(raw, 16).map_err(|_| {
                "DOCX_WATERMARK_PACKAGE_NOT_EQUIVALENT: invalid table-look bit mask".to_owned()
            })?;
            if raw.len() != 4 || bits & !0x07e0 != 0 {
                return Err(
                    "DOCX_WATERMARK_PACKAGE_NOT_EQUIVALENT: unknown table-look bits".into(),
                );
            }
            result.remove(&(WORD.into(), "val".into()));
            for (name, bit) in [
                ("firstRow", 0x20),
                ("lastRow", 0x40),
                ("firstColumn", 0x80),
                ("lastColumn", 0x100),
                ("noHBand", 0x200),
                ("noVBand", 0x400),
            ] {
                let value = match attribute(node, name) {
                    Some("1" | "true" | "on") => true,
                    Some("0" | "false" | "off") => false,
                    Some(_) => {
                        return Err(format!(
                            "DOCX_WATERMARK_PACKAGE_NOT_EQUIVALENT: invalid table-look {name}"
                        ));
                    }
                    None => bits & bit != 0,
                };
                result.insert((WORD.into(), name.into()), u8::from(value).to_string());
            }
        }
    }
    Ok(result)
}

fn visit(node: &Element, context: &Context<'_>, base: &Properties) -> Result<String, String> {
    let mut output = String::new();
    encode(&mut output, &node.namespace);
    encode(&mut output, &node.name);
    for ((namespace, name), value) in normalized_attributes(node, context)? {
        encode(&mut output, &namespace);
        encode(&mut output, &name);
        encode(&mut output, &value);
    }
    output.push('|');
    let mut paragraph_base = base.clone();
    if word(node, "p") {
        let (mut properties, run, identity) =
            context.styles.paragraph(styles::child(node, "pPr"))?;
        // A section boundary is structural content. Resolve its relationships
        // and defaults through this visitor instead of hashing its raw XML.
        if let Some(section) =
            styles::child(node, "pPr").and_then(|node| styles::child(node, "sectPr"))
        {
            properties.0.remove(&format!("{WORD}:sectPr:structure"));
            properties.0.insert(
                format!("{WORD}:sectPr:structure"),
                visit(section, context, base)?,
            );
        }
        encode(&mut output, &identity);
        encode(&mut output, &properties.encode());
        paragraph_base = run;
    }
    if word(node, "r") {
        let drawing_only = node.children.iter().any(|node| word(node, "drawing"))
            && node.children.iter().all(|node| {
                word(node, "drawing") || word(node, "rPr") || word(node, "lastRenderedPageBreak")
            });
        let (properties, identity) =
            context
                .styles
                .run(styles::child(node, "rPr"), base, drawing_only)?;
        encode(&mut output, &identity);
        encode(&mut output, &properties.encode());
    }
    let mut children = Vec::new();
    for item in &node.content {
        match item {
            Content::Child(index) => {
                let current = node
                    .children
                    .get(*index)
                    .ok_or("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: invalid XML child index")?;
                if cache(current, node, context)
                    || empty_default_property(current, node)
                    || word(node, "p") && word(current, "pPr")
                    || word(node, "r") && word(current, "rPr")
                {
                    continue;
                }
                children.push(visit(current, context, &paragraph_base)?);
            }
            Content::Text(text) => {
                if !text.trim().is_empty()
                    || node.namespace == WORD
                        && matches!(node.name.as_str(), "t" | "instrText" | "delText")
                {
                    encode(&mut output, "text");
                    encode(&mut output, text);
                }
            }
            Content::Comment(value) => {
                encode(&mut output, "comment");
                encode(&mut output, value);
            }
            Content::Instruction(value) => {
                encode(&mut output, "instruction");
                encode(&mut output, value);
            }
        }
    }
    if metadata_container(node) || word(node, "footnotes") || word(node, "endnotes") {
        children.sort();
    }
    for child in children {
        encode(&mut output, &child);
    }
    output.push('/');
    Ok(output)
}

pub(crate) fn canonical(node: &Element, context: &Context<'_>) -> Result<String, String> {
    visit(node, context, &context.styles.default_run())
}
