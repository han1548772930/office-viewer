//! Repeated table headers display the original control values through REF
//! fields. The author SDT, binding and repeating owner occur only once.
use office_io_common::conditional_format_xml::{Content, Element};

use super::{Plan, empty_like, invalid, metadata, owner, row_index, row_paths, word};
use crate::ExportError;

fn control(node: &Element) -> bool {
    super::super::native_flow::single_owner(node)
}

fn contains_control(node: &Element) -> bool {
    control(node) || node.children.iter().any(contains_control)
}

fn block_content(node: &Element) -> bool {
    ["p", "tbl", "tr", "tc"].iter().any(|name| word(node, name))
        || node.children.iter().any(block_content)
}

fn bookmark(plan: &mut Plan) -> Result<(Element, Element, String), ExportError> {
    let id = plan.next_control;
    plan.next_control = id
        .checked_add(1)
        .ok_or_else(|| invalid("repeated control bookmark identity capacity"))?;
    let name = format!("_OfficeHeaderValue{id}");
    let mut start = super::super::element("bookmarkStart");
    start.set_attr_ns(super::super::WORD_NS, "w:id", id.to_string());
    start.set_attr_ns(super::super::WORD_NS, "w:name", &name);
    let mut end = super::super::element("bookmarkEnd");
    end.set_attr_ns(super::super::WORD_NS, "w:id", id.to_string());
    Ok((start, end, name))
}

fn reference_group(
    plan: &mut Plan,
    source: &mut Element,
    repeated: &mut Element,
    group: &mut Vec<super::super::InlineContent>,
) -> Result<(), ExportError> {
    if group.is_empty() {
        return Ok(());
    }
    let (start, end, name) = bookmark(plan)?;
    source.push(start);
    let mut field = super::super::element("fldSimple");
    field.set_attr_ns(
        super::super::WORD_NS,
        "w:instr",
        format!(" REF {name} \\* MERGEFORMAT "),
    );
    field.set_attr_ns(super::super::WORD_NS, "w:dirty", "1");
    for content in group.drain(..) {
        super::super::push_content(&mut field, content.clone());
        super::super::push_content(source, content);
    }
    source.push(end);
    repeated.push(field);
    Ok(())
}

/// Split only at native control boundaries. Complete adjacent field runs and
/// hyperlinks remain in one bookmark, so REF never references half a field.
fn inline_content(
    plan: &mut Plan,
    node: &mut Element,
    inherited: bool,
    depth: usize,
) -> Result<Element, ExportError> {
    let original = node.clone();
    let mut source = empty_like(&original);
    let mut repeated = empty_like(&original);
    let mut group = Vec::new();
    for content in &original.content {
        if let Content::Child(index) = content {
            let child = original
                .children
                .get(*index)
                .ok_or_else(|| invalid("repeated control inline content address"))?;
            if metadata(child) {
                reference_group(plan, &mut source, &mut repeated, &mut group)?;
                source.push(child.clone());
                repeated.push(child.clone());
                continue;
            }
            if contains_control(child) {
                reference_group(plan, &mut source, &mut repeated, &mut group)?;
                let mut child = child.clone();
                let display = display_node(plan, &mut child, inherited, depth + 1)?;
                source.push(child);
                for fragment in display {
                    repeated.push(fragment);
                }
                continue;
            }
        }
        group.push(super::super::detach_content(&original, content)?);
    }
    reference_group(plan, &mut source, &mut repeated, &mut group)?;
    *node = source;
    Ok(repeated)
}

fn display_node(
    plan: &mut Plan,
    node: &mut Element,
    inherited: bool,
    depth: usize,
) -> Result<Vec<Element>, ExportError> {
    if depth > 64 {
        return Err(invalid("repeated control native nesting"));
    }
    let inherited = inherited || control(node);
    if inherited
        && (word(node, "p") || word(node, "sdtContent") && !node.children.iter().any(block_content))
    {
        return Ok(vec![inline_content(plan, node, inherited, depth)?]);
    }
    let mut repeated = empty_like(node);
    let contents = node.content.clone();
    for content in contents {
        match content {
            Content::Child(index) => {
                let child = node
                    .children
                    .get_mut(index)
                    .ok_or_else(|| invalid("repeated control native content address"))?;
                if metadata(child) {
                    repeated.push(child.clone());
                } else {
                    for fragment in display_node(plan, child, inherited, depth + 1)? {
                        repeated.push(fragment);
                    }
                }
            }
            content => repeated.content.push(content),
        }
    }
    if inherited && word(node, "sdt") {
        let body = repeated
            .children
            .into_iter()
            .find(|child| word(child, "sdtContent"))
            .ok_or_else(|| invalid("repeated control has no native content owner"))?;
        return Ok(body.children);
    }
    Ok(vec![repeated])
}

fn unwrap_controls(node: &mut Element) -> Result<(), ExportError> {
    let mut index = 0;
    while index < node.children.len() {
        unwrap_controls(&mut node.children[index])?;
        if control(&node.children[index]) {
            let body = node.children[index]
                .children
                .iter()
                .find(|child| word(child, "sdtContent"))
                .ok_or_else(|| invalid("repeated header control has no content owner"))?;
            let fragments = body.children.clone();
            let count = fragments.len();
            super::super::flow::splice(node, index, 1, fragments).map_err(ExportError::invalid)?;
            index += count;
        } else {
            index += 1;
        }
    }
    Ok(())
}

pub(super) fn prepare(
    plan: &mut Plan,
    source: &mut Element,
    header: &mut Element,
) -> Result<(), ExportError> {
    let source_rows = row_paths(source, "tr");
    for path in row_paths(header, "tr") {
        let index = row_index(owner(header, &path)?)?;
        let source_path = source_rows
            .iter()
            .find(|path| {
                owner(source, path)
                    .is_ok_and(|row| row_index(row).is_ok_and(|value| value == index))
            })
            .ok_or_else(|| invalid("repeated control source row vanished"))?;
        let mut inherited = false;
        for length in 1..source_path.len() {
            inherited |= control(owner(source, &source_path[..length])?);
        }
        let source_row =
            super::super::flow::owner_mut(source, source_path).map_err(ExportError::invalid)?;
        let mut display = display_node(plan, source_row, inherited, 0)?;
        if display.len() != 1 || !word(&display[0], "tr") {
            return Err(invalid(
                "repeated control must retain its complete row geometry",
            ));
        }
        *super::super::flow::owner_mut(header, &path).map_err(ExportError::invalid)? =
            display.remove(0);
    }
    unwrap_controls(header)
}
