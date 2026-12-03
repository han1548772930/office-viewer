//! A copied story keeps field instructions segmented across their original
//! runs while references within that copy follow its new bookmark names.
use super::super::super::bookmark_writer::Names;
use super::{flow, invalid, word};
use crate::ExportError;
use office_io_common::conditional_format_xml::{Content, Element};

#[derive(Default)]
struct Instruction {
    paths: Vec<Vec<u32>>,
    separated: bool,
}

fn collect(
    node: &Element,
    path: &mut Vec<u32>,
    stack: &mut Vec<Instruction>,
    instructions: &mut Vec<Vec<Vec<u32>>>,
) -> Result<(), ExportError> {
    if word(node, "fldChar") {
        match node.attribute_ns(super::WORD_NS, "fldCharType") {
            Some("begin") => {
                if stack.len() >= 512 {
                    return Err(invalid("repeated story field nesting budget"));
                }
                stack.push(Instruction::default());
            }
            Some("separate") => {
                if let Some(instruction) = stack.last_mut() {
                    instructions.push(std::mem::take(&mut instruction.paths));
                    instruction.separated = true;
                }
            }
            Some("end") => {
                if let Some(instruction) = stack.pop().filter(|instruction| !instruction.separated)
                {
                    instructions.push(instruction.paths);
                }
            }
            _ => {}
        }
    } else if word(node, "instrText") {
        if let Some(instruction) = stack
            .last_mut()
            .filter(|instruction| !instruction.separated)
        {
            instruction.paths.push(path.clone());
        }
    }
    for content in &node.content {
        let Content::Child(index) = content else {
            continue;
        };
        let child = node
            .children
            .get(*index)
            .ok_or_else(|| invalid("repeated field mixed content"))?;
        path.push(*index as u32);
        collect(child, path, stack, instructions)?;
        path.pop();
    }
    Ok(())
}

fn simple(node: &mut Element, names: &Names) {
    if word(node, "fldSimple") {
        if let Some(instruction) = node.attribute_ns(super::WORD_NS, "instr") {
            let instruction = names.instruction(instruction);
            node.set_attr_ns(super::WORD_NS, "w:instr", instruction);
        }
    }
    if word(node, "hyperlink") {
        if let Some(anchor) = node.attribute_ns(super::WORD_NS, "anchor") {
            let anchor = names.target(anchor).to_owned();
            node.set_attr_ns(super::WORD_NS, "w:anchor", anchor);
        }
    }
    for child in &mut node.children {
        simple(child, names);
    }
}

pub(super) fn rewrite(root: &mut Element, names: &Names) -> Result<(), ExportError> {
    simple(root, names);
    let mut instructions = Vec::new();
    collect(root, &mut Vec::new(), &mut Vec::new(), &mut instructions)?;
    for paths in instructions {
        let texts = paths
            .iter()
            .map(|path| {
                path.iter()
                    .try_fold(&*root, |node, index| {
                        node.children
                            .get(*index as usize)
                            .ok_or("repeated field source path vanished")
                    })
                    .map(|node| node.text.clone())
            })
            .collect::<Result<Vec<_>, _>>()
            .map_err(ExportError::invalid)?;
        let code = texts.concat();
        let Some((start, end, replacement)) = names.instruction_edit(&code) else {
            continue;
        };
        let mut cursor = 0;
        let mut inserted = false;
        for (path, mut text) in paths.into_iter().zip(texts) {
            let limit = cursor + text.len();
            if !inserted && start <= limit || start < limit && end > cursor {
                let local_start = start.saturating_sub(cursor).min(text.len());
                let local_end = end.saturating_sub(cursor).min(text.len());
                if !text.is_char_boundary(local_start) || !text.is_char_boundary(local_end) {
                    return Err(invalid(
                        "repeated field reference splits an instruction character",
                    ));
                }
                text.replace_range(
                    local_start..local_end,
                    if inserted { "" } else { &replacement },
                );
                inserted = true;
                flow::owner_mut(root, &path)
                    .map_err(ExportError::invalid)?
                    .set_text(text);
            }
            cursor = limit;
        }
    }
    Ok(())
}
