//! Line carriers keep a single native SDT/table/note owner. Saved pagination
//! hints preserve source positions; they do not force a footnote onto a page.
use super::{
    detach_content, element, flow, has_marker, invalid, marker_run, push_content, table_flow, word,
};
use crate::ExportError;
use office_io_common::chart_xml;
use office_io_common::conditional_format_xml::{Content, Element};
use office_io_common::document_watermark::{self as contract, WORD_DRAWING_NS, WORD_NS};
use std::collections::{BTreeMap, BTreeSet};

const WORD14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
const WORD15: &str = "http://schemas.microsoft.com/office/word/2012/wordml";

pub(super) fn single_owner(node: &Element) -> bool {
    word(node, "sdt")
        && node
            .children
            .iter()
            .find(|child| word(child, "sdtPr"))
            .is_some_and(|properties| {
                properties.children.iter().any(|child| {
                    [WORD_NS, WORD14, WORD15].contains(&child.namespace.as_str())
                        && [
                            "dataBinding",
                            "date",
                            "dropDownList",
                            "comboBox",
                            "picture",
                            "checkbox",
                            "repeatingSection",
                            "repeatingSectionItem",
                            "docPartObj",
                            "docPartList",
                            "citation",
                            "equation",
                        ]
                        .contains(&child.name.as_str())
                })
            })
}
pub(super) fn contains_single_owner(node: &Element) -> bool {
    single_owner(node) || node.children.iter().any(contains_single_owner)
}
pub(super) fn binding_stores(
    node: &Element,
    stores: &mut BTreeSet<String>,
    depth: usize,
) -> Result<(), ExportError> {
    if depth > 64 {
        return Err(invalid("native binding dependency nesting"));
    }
    if word(node, "sdtPr") {
        for binding in &node.children {
            if [WORD_NS, WORD15].contains(&binding.namespace.as_str())
                && binding.name == "dataBinding"
            {
                let attribute = |name| {
                    binding
                        .attribute_ns(WORD_NS, name)
                        .or_else(|| binding.attribute_ns(WORD15, name))
                };
                if attribute("xpath").is_some_and(|xpath| !xpath.is_empty()) {
                    if let Some(store) = attribute("storeItemID").filter(|store| !store.is_empty())
                    {
                        stores.insert(store.to_lowercase());
                    }
                }
            }
        }
    }
    for child in &node.children {
        binding_stores(child, stores, depth + 1)?;
    }
    Ok(())
}

fn drawing_id(drawing: &Element) -> Result<Option<&str>, ExportError> {
    if !word(drawing, "drawing") {
        return Ok(None);
    }
    let anchors = drawing
        .children
        .iter()
        .filter(|child| child.is(WORD_DRAWING_NS, "anchor"))
        .collect::<Vec<_>>();
    let [anchor] = anchors.as_slice() else {
        return Ok(None);
    };
    let properties = anchor
        .children
        .iter()
        .filter(|child| child.is(WORD_DRAWING_NS, "docPr"))
        .collect::<Vec<_>>();
    let [property] = properties.as_slice() else {
        return Err(invalid("native line carrier drawing identity"));
    };
    Ok(property.attribute_ns("", "id"))
}
fn reanchor_all(
    node: &mut Element,
    origins: &BTreeMap<String, Option<f64>>,
    signatures: &mut BTreeMap<String, String>,
    depth: usize,
) -> Result<(), ExportError> {
    if depth > 64 {
        return Err(invalid("native line carrier nesting"));
    }
    // Staged table carriers are moved to a real page-break paragraph by the
    // table projector. They already use that physical page's coordinates.
    if node.namespace == table_flow::PRIVATE {
        return Ok(());
    }
    if let Some(id) = drawing_id(node)?
        .filter(|id| origins.contains_key(*id))
        .map(str::to_owned)
    {
        let top = origins
            .get(&id)
            .copied()
            .flatten()
            .filter(|top| top.is_finite() && (0.0..=1e6).contains(top))
            .ok_or_else(|| {
                invalid("a native owner-preserving carrier needs its measured source line")
            })?;
        let anchor = node
            .children
            .iter_mut()
            .find(|child| child.is(WORD_DRAWING_NS, "anchor"))
            .ok_or_else(|| invalid("native line carrier anchor"))?;
        let position = anchor
            .children
            .iter_mut()
            .find(|child| child.is(WORD_DRAWING_NS, "positionV"))
            .ok_or_else(|| invalid("native line carrier vertical position"))?;
        if position.attribute_ns("", "relativeFrom") != Some("page") {
            return Err(invalid(
                "native line carrier must start from its prepared page coordinates",
            ));
        }
        let offsets = position
            .children
            .iter()
            .filter(|child| child.is(WORD_DRAWING_NS, "posOffset"))
            .collect::<Vec<_>>();
        let [offset] = offsets.as_slice() else {
            return Err(invalid("native line carrier vertical offset"));
        };
        let current = offset
            .content
            .iter()
            .filter_map(|content| {
                if let Content::Text(text) = content {
                    Some(text.as_str())
                } else {
                    None
                }
            })
            .collect::<String>();
        let current = current
            .trim()
            .parse::<i64>()
            .map_err(|_| invalid("native line carrier page offset"))?;
        let next = current
            .checked_sub((top * 9525.0).round() as i64)
            .ok_or_else(|| invalid("native line carrier offset overflow"))?;
        let offset = position
            .children
            .iter_mut()
            .find(|child| child.is(WORD_DRAWING_NS, "posOffset"))
            .ok_or_else(|| invalid("native line carrier offset"))?;
        offset.text.clear();
        offset.children.clear();
        offset.content = vec![Content::Text(next.to_string())];
        position.set_attr("relativeFrom", "line");
        let signature = contract::native_signature(
            &chart_xml::parse(&node.render()).map_err(ExportError::invalid)?,
        );
        if signatures.insert(id, signature).is_some() {
            return Err(invalid("a native line carrier drawing was emitted twice"));
        }
        return Ok(());
    }
    for child in &mut node.children {
        reanchor_all(child, origins, signatures, depth + 1)?;
    }
    Ok(())
}

/// A normal table with complete source cursors is physically fragmented by
/// table_flow. All other table/native-control/note carriers retain their owner.
pub(super) fn prepare(
    part: &str,
    node: &mut Element,
    tables: &table_flow::Planner,
    origins: &BTreeMap<String, Option<f64>>,
    markers: &BTreeSet<String>,
    keep_owner: bool,
    inside_table: bool,
    signatures: &mut BTreeMap<String, String>,
    depth: usize,
) -> Result<(), ExportError> {
    if depth > 64 {
        return Err(invalid("native carrier owner nesting"));
    }
    let keep_owner = keep_owner || single_owner(node);
    if word(node, "tbl") {
        if keep_owner
            || contains_single_owner(node)
            || has_marker(node, markers)
            || !tables.has_for(part, node)
        {
            return reanchor_all(node, origins, signatures, depth);
        }
        return Ok(());
    }
    if word(node, "p") {
        if keep_owner || inside_table || contains_single_owner(node) {
            return reanchor_all(node, origins, signatures, depth);
        }
        return Ok(());
    }
    for child in &mut node.children {
        prepare(
            part,
            child,
            tables,
            origins,
            markers,
            keep_owner,
            inside_table,
            signatures,
            depth + 1,
        )?;
    }
    Ok(())
}

fn saved_break_run() -> Element {
    let mut run = element("r");
    run.push(element("lastRenderedPageBreak"));
    run
}
fn saved_break_before(node: &Element, index: usize) -> bool {
    index
        .checked_sub(1)
        .and_then(|previous| node.children.get(previous))
        .is_some_and(|previous| {
            word(previous, "r")
                && previous
                    .children
                    .iter()
                    .any(|child| word(child, "lastRenderedPageBreak"))
                && previous.children.iter().all(|child| {
                    word(child, "rPr")
                        || word(child, "drawing")
                        || word(child, "lastRenderedPageBreak")
                })
        })
}
fn carrier_ids(
    run: &Element,
    markers: &BTreeSet<String>,
    consumed: &mut BTreeSet<String>,
) -> Result<(), ExportError> {
    for drawing in &run.children {
        if let Some(id) = drawing_id(drawing)?.filter(|id| markers.contains(*id)) {
            if !consumed.insert(id.into()) {
                return Err(invalid("a native source line has a duplicate carrier"));
            }
        }
    }
    Ok(())
}
fn hints(
    node: &mut Element,
    markers: &BTreeSet<String>,
    consumed: &mut BTreeSet<String>,
    tokens: Option<&BTreeSet<String>>,
    seen_tokens: &mut BTreeSet<String>,
    depth: usize,
) -> Result<(), ExportError> {
    if depth > 64 {
        return Err(invalid("native continuation hint nesting"));
    }
    let mut index = 0;
    while index < node.children.len() {
        let child = &node.children[index];
        if child.is(table_flow::PRIVATE, "cut")
            && tokens.is_some_and(|tokens| {
                child
                    .attribute_ns("", "boundary")
                    .is_some_and(|token| tokens.contains(token))
            })
        {
            if let Some(token) = child.attribute_ns("", "boundary") {
                seen_tokens.insert(token.into());
            }
            let replacement = if saved_break_before(node, index) {
                Vec::new()
            } else {
                vec![saved_break_run()]
            };
            let count = replacement.len();
            flow::splice(node, index, 1, replacement).map_err(ExportError::invalid)?;
            index += count;
        } else if marker_run(child, markers) {
            carrier_ids(child, markers, consumed)?;
            if !saved_break_before(node, index) {
                node.children[index].insert_before(|_| true, element("lastRenderedPageBreak"));
            }
            index += 1;
        } else {
            hints(
                &mut node.children[index],
                markers,
                consumed,
                tokens,
                seen_tokens,
                depth + 1,
            )?;
            index += 1;
        }
    }
    compact_control(node)?;
    Ok(())
}

fn marker_only(run: &Element) -> bool {
    word(run, "r")
        && run.children.iter().all(|child| {
            word(child, "rPr") || word(child, "drawing") || word(child, "lastRenderedPageBreak")
        })
}
fn run_properties(run: &Element) -> Option<String> {
    run.children
        .iter()
        .find(|child| word(child, "rPr"))
        .map(flow::signature)
}
fn join_runs(left: &Element, right: &Element) -> Result<Element, ExportError> {
    let prototype = if marker_only(left) && !marker_only(right) {
        right
    } else {
        left
    };
    let mut result = prototype.clone();
    result.children.clear();
    result.content.clear();
    result.text.clear();
    if let Some(properties) = prototype.children.iter().find(|child| word(child, "rPr")) {
        result.push(properties.clone());
    }
    for run in [left, right] {
        for content in &run.content {
            if matches!(content, Content::Child(index) if run.children.get(*index).is_some_and(|child| word(child, "rPr")))
            {
                continue;
            }
            push_content(&mut result, detach_content(run, content)?);
        }
    }
    Ok(result)
}
/// Physical events split an otherwise single plain-text run. Join equal
/// formatting and zero-text carrier runs, keeping all field/note/bookmark
/// event order; never change the SDT value, binding, type, lock or native ID.
fn compact_runs(node: &mut Element) -> Result<(), ExportError> {
    let mut index = 1;
    while index < node.children.len() {
        let left = &node.children[index - 1];
        let right = &node.children[index];
        let adjacent = node.content.windows(2).any(|pair| matches!(pair, [Content::Child(a), Content::Child(b)] if *a == index - 1 && *b == index));
        if adjacent
            && word(left, "r")
            && word(right, "r")
            && (marker_only(left)
                || marker_only(right)
                || left.attrs == right.attrs
                    && left.attribute_namespaces == right.attribute_namespaces
                    && run_properties(left) == run_properties(right))
        {
            let joined = join_runs(left, right)?;
            flow::splice(node, index - 1, 2, vec![joined]).map_err(ExportError::invalid)?;
        } else {
            index += 1;
        }
    }
    for child in &mut node.children {
        if word(child, "p") {
            compact_runs(child)?;
        }
    }
    Ok(())
}
fn compact_control(node: &mut Element) -> Result<(), ExportError> {
    if word(node, "sdt")
        && node
            .children
            .iter()
            .find(|child| word(child, "sdtPr"))
            .is_some_and(|properties| properties.children.iter().any(|child| word(child, "text")))
    {
        if let Some(body) = node
            .children
            .iter_mut()
            .find(|child| word(child, "sdtContent"))
        {
            compact_runs(body)?;
        }
    }
    Ok(())
}
/// Block-level plain-text controls own the paragraph visited by page_flow.
/// Compact their cache after all nested paragraph/table replacements, without
/// moving those owner addresses or changing SDT properties.
fn compact_selected_controls(
    node: &mut Element,
    markers: &BTreeSet<String>,
    selected: bool,
    authored: Option<&BTreeSet<String>>,
    depth: usize,
) -> Result<(), ExportError> {
    if depth > 64 {
        return Err(invalid("native control cache nesting"));
    }
    for child in &mut node.children {
        compact_selected_controls(child, markers, selected, authored, depth + 1)?;
    }
    if has_marker(node, markers) == selected
        && authored.is_none_or(|authored| has_marker(node, authored))
    {
        compact_control(node)?;
    }
    Ok(())
}
pub(super) fn compact_controls(
    node: &mut Element,
    markers: &BTreeSet<String>,
) -> Result<(), ExportError> {
    compact_selected_controls(node, markers, true, None, 0)
}
pub(super) fn compact_unbroken_controls(
    node: &mut Element,
    markers: &BTreeSet<String>,
    authored: &BTreeSet<String>,
) -> Result<(), ExportError> {
    compact_selected_controls(node, markers, false, Some(authored), 0)
}
pub(super) fn contained_drawings(
    node: &Element,
    expected: &BTreeSet<String>,
    found: &mut BTreeSet<String>,
    depth: usize,
) -> Result<(), ExportError> {
    if depth > 64 {
        return Err(invalid("native carrier identity nesting"));
    }
    if let Some(id) = drawing_id(node)?.filter(|id| expected.contains(*id)) {
        if !found.insert(id.into()) {
            return Err(invalid(
                "a native owner contains duplicate source line drawings",
            ));
        }
    }
    for child in &node.children {
        contained_drawings(child, expected, found, depth + 1)?;
    }
    Ok(())
}
pub(super) fn paragraph(
    node: &Element,
    markers: &BTreeSet<String>,
    consumed: &mut BTreeSet<String>,
) -> Result<Element, ExportError> {
    let mut result = node.clone();
    hints(
        &mut result,
        markers,
        consumed,
        None,
        &mut BTreeSet::new(),
        0,
    )?;
    Ok(result)
}
pub(super) fn table(
    node: &Element,
    markers: &BTreeSet<String>,
    tokens: &BTreeSet<String>,
) -> Result<Element, ExportError> {
    let mut result = node.clone();
    let mut consumed = BTreeSet::new();
    let mut seen_tokens = BTreeSet::new();
    hints(
        &mut result,
        markers,
        &mut consumed,
        Some(tokens),
        &mut seen_tokens,
        0,
    )?;
    if consumed != *markers {
        return Err(invalid(
            "a retained native table is missing a source line carrier",
        ));
    }
    // Row-start boundaries have no partial paragraphs and therefore no cut;
    // their drawing itself is the complete native continuation position.
    table_flow::strip_private(&mut result);
    Ok(result)
}
