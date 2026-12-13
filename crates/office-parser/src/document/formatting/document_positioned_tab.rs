//! A positioned tab has one UTF-16 unit and a run-local alignment declaration.
//! Keep the original Word fragment on the source paragraph throughout extraction.
use std::collections::BTreeMap;
use duke_pages::{ParagraphChildNode, ParagraphNode, parse::{ParseContext, ParsedStyleSheet, parse_paragraph}};
use office_io_common::{chart_xml::{self, Node}, document_content_controls::{word, word_attribute}};
use serde_json::{Value, json};
use crate::document_format_sidecar::{Element, parse_xml};
use crate::document_native_xml::{complete_fragment, standard_word_namespaces};

type Scope = BTreeMap<String, String>;

pub(crate) fn declaration(node: &Node) -> Result<Value, String> {
    if !word(node, "ptab") || !node.children.is_empty() || !node.text.trim().is_empty()
        || node.expanded_attrs.iter().any(|(namespace, values)| {
            node.namespace.as_deref() != Some(namespace.as_str()) || values.keys().any(|key| {
                !matches!(key.as_str(), "alignment" | "relativeTo" | "leader")
            })
        })
    {
        return Err("Unrecognized positioned tab content".into());
    }
    let alignment = match word_attribute(node, "alignment") {
        Some("left") => 1, Some("center") => 2, Some("right") => 3,
        _ => return Err("Unsupported positioned tab alignment".into()),
    };
    let relative = word_attribute(node, "relativeTo")
        .filter(|value| matches!(*value, "margin" | "indent"))
        .ok_or("Unsupported positioned tab reference")?;
    let leader = match word_attribute(node, "leader") {
        Some("none") => 1, Some("dot") => 2, Some("hyphen") => 3,
        Some("underscore") => 4, Some("middleDot") => 6,
        _ => return Err("Unsupported positioned tab leader".into()),
    };
    Ok(json!({"alignment": alignment, "relativeTo": relative, "leader": leader}))
}

fn expanded(xml: &str, raw: &Element, inherited: &Scope) -> Result<Node, String> {
    let mut namespaces = standard_word_namespaces();
    namespaces.extend(inherited.clone());
    chart_xml::parse(&complete_fragment(xml, raw, &namespaces)?)
}

pub(crate) fn read(xml: &str, raw: &Element, inherited: &Scope) -> Result<Value, String> {
    declaration(&expanded(xml, raw, inherited)?)
}

fn collect(raw: &Element, node: &Node, run: bool, spans: &mut Vec<(usize, usize)>) -> Result<(), String> {
    if ["del", "moveFrom", "sdt", "pPr", "rPr", "drawing", "pict", "object"].iter().any(|name| word(node, name)) {
        return Ok(());
    }
    if word(node, "ptab") {
        if !run { return Err("Positioned tab outside a Word run".into()); }
        declaration(node)?;
        spans.push((raw.start, raw.end));
        return Ok(());
    }
    if raw.children.len() != node.children.len() { return Err("Ambiguous positioned tab XML".into()); }
    for (source, child) in raw.children.iter().zip(&node.children) {
        collect(source, child, word(node, "r"), spans)?;
    }
    Ok(())
}

/// Reparse just this paragraph. The sentinel exists only in the temporary XML.
/// Match all other children before reusing their actual image/link/field owners.
pub(crate) fn project(paragraph: &ParagraphNode, context: &ParseContext<'_, &ParsedStyleSheet>,
    inherited: &Scope) -> Result<Option<ParagraphNode>, String> {
    let Some(source) = paragraph.source_xml.as_deref().filter(|xml| xml.contains("ptab")) else { return Ok(None); };
    let xml = crate::document_sdt_projection::expand_native_sdt_xml(source, inherited)?;
    let raw = parse_xml(&xml)?;
    let mut spans = Vec::new();
    collect(&raw, &expanded(&xml, &raw, inherited)?, false, &mut spans)?;
    if spans.is_empty() { return Ok(None); }
    const MARK: &str = "\u{e000}OfficePTab\u{e001}";
    if xml.contains(MARK) || paragraph.children.iter().any(|child| matches!(child,
        ParagraphChildNode::Text(run) if run.text.contains(MARK))) {
        return Err("Ambiguous positioned tab marker".into());
    }
    let mut projected = String::with_capacity(xml.len());
    let mut cursor = 0;
    for &(start, end) in &spans {
        projected.push_str(&xml[cursor..start]);
        projected.push_str("<w:t>");
        projected.push_str(MARK);
        projected.push_str("</w:t>");
        cursor = end;
    }
    projected.push_str(&xml[cursor..]);
    let mut parsed = parse_paragraph(&projected, context);
    let empty = matches!(paragraph.children.as_slice(), [ParagraphChildNode::Text(run)]
        if run.text.is_empty() && run.note_reference.is_none() && run.field_instruction.is_none());
    let mut boundaries = Vec::new();
    let mut inserted = 0;
    for (index, child) in parsed.children.iter_mut().enumerate() {
        if let ParagraphChildNode::Text(run) = child && run.text == MARK {
            run.text = "\t".into();
            inserted += 1;
            continue;
        }
        let prior = paragraph.children.get(boundaries.len()).ok_or("Unexpected positioned tab child")?;
        if std::mem::discriminant(prior) != std::mem::discriminant(child)
            || matches!((&*child, prior), (ParagraphChildNode::Text(a), ParagraphChildNode::Text(b)) if a.text != b.text)
        { return Err("Positioned tab projection changed surrounding runs".into()); }
        *child = prior.clone();
        boundaries.push(index);
    }
    if inserted != spans.len() || boundaries.len() != paragraph.children.len() && !(empty && boundaries.is_empty()) {
        return Err("Positioned tab count differs from native paragraph".into());
    }
    if empty && boundaries.is_empty() { boundaries.push(0); }
    boundaries.push(parsed.children.len());
    parsed.comment_ranges = paragraph.comment_ranges.clone();
    for comment in parsed.comment_ranges.iter_mut().flatten() {
        comment.child_start = *boundaries.get(comment.child_start).ok_or("Invalid comment start")?;
        comment.child_end = *boundaries.get(comment.child_end).ok_or("Invalid comment end")?;
    }
    Ok(Some(parsed))
}
