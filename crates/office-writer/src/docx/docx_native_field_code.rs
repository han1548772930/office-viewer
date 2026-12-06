//! Re-emit literal Word field instructions without projecting their caches into the model.

use std::collections::BTreeMap;
use std::collections::HashMap;

use serde_json::Value;

use super::super::{WriteContext, get, source_xml, xml_attribute};
use crate::ExportError;

pub(super) struct PacketBoundary {
    pub paragraph: usize,
    pub offset: usize,
    pub rank: usize,
    pub xml: String,
}

pub(super) struct Packet {
    pub begin: (usize, usize),
    pub begin_position: (usize, usize, usize),
    pub boundaries: Vec<PacketBoundary>,
    pub has_separator: bool,
}

/// Resolve retained code against the same visible paragraphs used by fields.
/// Code has no editable characters, even when Word places it in several paragraphs.
pub(super) fn packet(
    context: &mut WriteContext<'_>,
    source: &Value,
    original: &str,
    paragraphs: &[super::Paragraph<'_>],
    by_id: &HashMap<String, usize>,
    result_paragraph: usize,
    result: (usize, usize),
) -> Result<Option<Packet>, ExportError> {
    let Some(packet) = source.get("instructionPacket") else {
        return Ok(None);
    };
    if get(packet, "version").as_u64() != Some(1) {
        return Err(ExportError::invalid("原生字段指令集合版本无效。"));
    }
    let has_separator = get(packet, "hasSeparator")
        .as_bool()
        .ok_or_else(|| ExportError::invalid("原生字段分隔状态无效。"))?;
    let resolve = |value: &Value| -> Result<(usize, usize, usize), ExportError> {
        let id = get(value, "blockId")
            .as_str()
            .ok_or_else(|| ExportError::invalid("原生字段指令段落标识缺失。"))?;
        let index = *by_id
            .get(id)
            .ok_or_else(|| ExportError::invalid("原生字段指令段落不存在。"))?;
        let offset = super::offset(value, "offset")?;
        if super::slice_utf16(&paragraphs[index].text, offset, offset).is_none() {
            return Err(ExportError::invalid("原生字段指令坐标拆分了 UTF-16 字符。"));
        }
        let rank = paragraphs[index]
            .note_positions
            .boundary_rank(offset, Some(super::offset(value, "noteReferenceCount")?))?;
        Ok((index, offset, rank))
    };
    let begin = resolve(get(packet, "begin"))?;
    let end = (
        result_paragraph,
        result.0 - paragraphs[result_paragraph].absolute,
        result.1,
    );
    if begin > end || begin.0 == end.0 && begin != end {
        return Err(ExportError::invalid(
            "原生字段指令范围包含可见内容或端点顺序相反。",
        ));
    }
    if begin.0 != end.0 {
        let first = &paragraphs[begin.0];
        if begin.1 != first.text.encode_utf16().count()
            || begin.2 != first.note_positions.reference_count()
            || end.1 != 0
            || end.2 != 0
            || paragraphs[begin.0 + 1..end.0].iter().any(|paragraph| {
                !paragraph.text.is_empty() || paragraph.note_positions.reference_count() != 0
            })
        {
            return Err(ExportError::invalid("跨段原生字段指令范围包含可见内容。"));
        }
    }
    let parts = get(packet, "parts")
        .as_array()
        .filter(|parts| !parts.is_empty() && parts.len() <= 100_000)
        .ok_or_else(|| ExportError::invalid("原生字段指令片段缺失或超出预算。"))?;
    let mut previous = begin;
    let mut positions = Vec::with_capacity(parts.len());
    let mut xml = Vec::with_capacity(parts.len());
    for part in parts {
        let at = resolve(part)?;
        if at < previous || at > end {
            return Err(ExportError::invalid("原生字段指令片段顺序无效。"));
        }
        positions.push(at);
        previous = at;
        xml.push(
            get(part, "xml")
                .as_str()
                .filter(|text| !text.trim().is_empty())
                .ok_or_else(|| ExportError::invalid("原生字段指令 XML 缺失。"))?,
        );
    }
    let rendered = prepare(context, source, original, &xml)?;
    let boundaries = positions
        .into_iter()
        .zip(rendered)
        .map(|((paragraph, offset, rank), xml)| PacketBoundary {
            paragraph,
            offset,
            rank,
            xml,
        })
        .collect();
    Ok(Some(Packet {
        begin: (paragraphs[begin.0].absolute + begin.1, begin.2),
        begin_position: begin,
        boundaries,
        has_separator,
    }))
}

#[derive(Clone, Copy)]
struct CodeFrame {
    index: usize,
    separated: bool,
    simple: bool,
}

struct Code<'xml> {
    frames: Vec<CodeFrame>,
    instructions: Vec<Vec<&'xml mut String>>,
}

impl<'xml> Code<'xml> {
    fn new() -> Self {
        Self {
            frames: vec![CodeFrame {
                index: 0,
                separated: false,
                simple: false,
            }],
            instructions: vec![Vec::new()],
        }
    }

    fn visit(&mut self, node: &'xml mut source_xml::Element) -> Result<(), ExportError> {
        let invalid = || ExportError::invalid("原生字段指令包含无效的嵌套边界或 Word 内容。");
        if node.is_word("rPr") {
            return Ok(());
        }
        if node.attributes.iter().any(|attribute| {
            attribute.name.starts_with("r:") || attribute.namespace.ends_with("/relationships")
        }) {
            return Err(ExportError::unsupported(
                "原生字段指令中的对象关系缺少源包绑定。",
            ));
        }
        if node.is_word("fldChar") {
            let depth = self.frames.len();
            let frame = self.frames.last().copied().ok_or_else(invalid)?;
            match node.attribute("fldCharType") {
                Some("begin") if depth < 513 => {
                    self.frames.push(CodeFrame {
                        index: self.instructions.len(),
                        separated: false,
                        simple: false,
                    });
                    self.instructions.push(Vec::new());
                }
                Some("separate") if depth > 1 && !frame.separated => {
                    self.frames[depth - 1].separated = true
                }
                Some("end") if depth > 1 && !frame.simple => {
                    self.frames.pop();
                }
                _ => return Err(invalid()),
            }
            return Ok(());
        }
        let simple = node.is_word("fldSimple");
        if simple {
            if self.frames.len() >= 513 {
                return Err(ExportError::invalid("嵌套域指令层级超出 512。"));
            }
            let instruction = node
                .attributes
                .iter_mut()
                .find(|attribute| {
                    attribute.namespace == source_xml::WORD_NAMESPACE && attribute.local == "instr"
                })
                .ok_or_else(invalid)?;
            self.frames.push(CodeFrame {
                index: self.instructions.len(),
                separated: true,
                simple: true,
            });
            self.instructions.push(vec![&mut instruction.value]);
        } else if node.is_word("instrText") {
            let frame = self.frames.last().ok_or_else(invalid)?;
            if frame.separated {
                return Err(invalid());
            }
            for content in &mut node.content {
                match content {
                    source_xml::Content::Text(text) => self.instructions[frame.index].push(text),
                    source_xml::Content::Element(_) => return Err(invalid()),
                }
            }
            return Ok(());
        } else if ![
            "r",
            "t",
            "tab",
            "br",
            "cr",
            "noBreakHyphen",
            "softHyphen",
            "sym",
            "smartTag",
            "customXml",
            "hyperlink",
            "proofErr",
            "lastRenderedPageBreak",
        ]
        .iter()
        .any(|name| node.is_word(name))
        {
            return Err(invalid());
        }
        let depth = self.frames.len();
        for content in &mut node.content {
            if let source_xml::Content::Element(child) = content {
                self.visit(child)?;
            }
        }
        if simple {
            if self.frames.len() != depth {
                return Err(invalid());
            }
            self.frames.pop();
        }
        Ok(())
    }
}

fn replace_code(parts: &mut [&mut String], original: &str, replaced: &str) {
    if original == replaced {
        return;
    }
    let start = original
        .chars()
        .zip(replaced.chars())
        .take_while(|(left, right)| left == right)
        .map(|(character, _)| character.len_utf8())
        .sum::<usize>();
    let suffix = original[start..]
        .chars()
        .rev()
        .zip(replaced[start..].chars().rev())
        .take_while(|(left, right)| left == right)
        .map(|(character, _)| character.len_utf8())
        .sum::<usize>();
    let old_end = original.len() - suffix;
    let replacement = &replaced[start..replaced.len() - suffix];
    let mut cursor = 0;
    let mut inserted = false;
    for part in parts {
        let end = cursor + part.len();
        if !inserted && start <= end || start < end && old_end > cursor {
            let local_start = start.saturating_sub(cursor).min(part.len());
            let local_end = old_end.saturating_sub(cursor).min(part.len());
            part.replace_range(
                local_start..local_end,
                if inserted { "" } else { replacement },
            );
            inserted = true;
        }
        cursor = end;
    }
}

pub(super) fn prepare(
    context: &mut WriteContext<'_>,
    source: &Value,
    original: &str,
    parts: &[&str],
) -> Result<Vec<String>, ExportError> {
    let namespaces = get(source, "instructionNamespaces")
        .as_object()
        .into_iter()
        .flatten()
        .map(|(prefix, namespace)| {
            let namespace = namespace
                .as_str()
                .ok_or_else(|| ExportError::invalid("字段指令命名空间无效。"))?;
            if prefix == "w" || prefix == "r" {
                return Ok(String::new());
            }
            if prefix.is_empty() {
                return Ok(format!(" xmlns=\"{}\"", xml_attribute(namespace)));
            }
            if !source_xml::valid_name(prefix) {
                return Err(ExportError::invalid("字段指令命名空间前缀无效。"));
            }
            Ok(format!(" xmlns:{prefix}=\"{}\"", xml_attribute(namespace)))
        })
        .collect::<Result<String, ExportError>>()?;
    let mut roots = parts.iter().map(|part| {
        let mut root = source_xml::parse_xml(&format!("<w:p xmlns:w=\"{}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"{namespaces}>{part}</w:p>", source_xml::WORD_NAMESPACE), false)
            .map_err(ExportError::invalid)?;
        source_xml::canonicalize_office_namespaces(&mut root).map_err(ExportError::invalid)?;
        Ok(root)
    }).collect::<Result<Vec<_>, ExportError>>()?;
    let mut code = Code::new();
    for root in &mut roots {
        for content in &mut root.content {
            match content {
                source_xml::Content::Element(child)
                    if child.is_word("r") || child.is_word("fldSimple") =>
                {
                    code.visit(child)?
                }
                source_xml::Content::Text(text) if text.trim().is_empty() => {}
                _ => {
                    return Err(ExportError::invalid(
                        "字段指令片段必须由 Word 运行或简单字段组成。",
                    ));
                }
            }
        }
    }
    if code.frames.len() != 1 {
        return Err(ExportError::invalid("嵌套域指令缺少结束边界。"));
    }
    for (index, fragments) in code.instructions.iter_mut().enumerate() {
        let literal = fragments
            .iter()
            .map(|part| part.as_str())
            .collect::<String>();
        let current = if index == 0 {
            let baseline = get(source, "instructionBaseline")
                .as_str()
                .or_else(|| get(source, "instruction").as_str())
                .unwrap_or(original);
            if literal.trim() != baseline.trim() {
                return Err(ExportError::invalid(
                    "字段指令原生来源与当前指令文本不一致。",
                ));
            }
            if literal.trim() == original {
                literal.to_owned()
            } else {
                format!(
                    "{}{original}{}",
                    &literal[..literal.len() - literal.trim_start().len()],
                    &literal[literal.trim_end().len()..]
                )
            }
        } else {
            literal.to_owned()
        };
        if current.trim().is_empty() {
            return Err(ExportError::invalid("嵌套域指令缺少字段代码。"));
        }
        replace_code(
            fragments,
            &literal,
            &context.bookmarks.names.instruction(&current),
        );
    }
    drop(code);
    let mut rendered = Vec::with_capacity(roots.len());
    for mut root in roots {
        context
            .source_styles
            .restore_story(&mut root)
            .map_err(ExportError::invalid)?;
        let scope = root
            .attributes
            .iter()
            .filter(|attribute| attribute.namespace == source_xml::XMLNS_NAMESPACE)
            .map(|attribute| {
                (
                    attribute
                        .name
                        .strip_prefix("xmlns:")
                        .unwrap_or("")
                        .to_owned(),
                    attribute.value.clone(),
                )
            })
            .collect::<BTreeMap<_, _>>();
        rendered.push(
            root.children()
                .filter(|child| !child.is_word("pPr"))
                .map(|child| child.render(Some(&scope)))
                .collect(),
        );
    }
    Ok(rendered)
}
