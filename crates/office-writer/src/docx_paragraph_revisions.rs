//! Whole body paragraphs own both a paragraph mark and their content in DOCX.

use std::collections::HashMap;
use std::collections::HashSet;
use std::mem;

use serde::Deserialize;
use serde_json::Value;

use super::CONTENT_NAMESPACES;
use super::ExportError;
use super::get;
use super::revision_writer::Kind;
use super::revision_writer::Revision;
use super::revision_writer::deleted_text;
use super::revision_writer::source_author_attribute;
use super::source_xml;
use super::source_xml::Attribute;
use super::source_xml::Content;
use super::source_xml::Element;
use super::xml_attribute;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct ParagraphRevision {
    pub(super) id: String,
    pub(super) author: String,
    pub(super) source_author_id: Option<String>,
    pub(super) date: Option<String>,
    kind: Kind,
    block_id: Option<String>,
    block: Option<Value>,
    before_block_id: Option<String>,
    #[serde(default)]
    pub(super) children: Vec<Revision>,
}

#[derive(Default)]
pub(super) struct Plan {
    marks: HashMap<String, Mark>,
    deleted: HashMap<String, Vec<Value>>,
    deleted_ids: HashSet<String>,
}

fn invalid(detail: &str) -> ExportError {
    ExportError::invalid(format!("DOCX_PARAGRAPH_REVISION: {detail}"))
}

fn supported_runs(block: &Value) -> Result<&[Value], ExportError> {
    let metadata = get(block, "metadata");
    if !matches!(get(block, "type").as_str(), Some("paragraph" | "heading"))
        || get(block, "children")
            .as_array()
            .is_some_and(|v| !v.is_empty())
        || ["columns", "list", "checklist", "sectionBreak"]
            .into_iter()
            .any(|key| !get(block, key).is_null())
        || [
            "documentTextFields",
            "nativeFieldSource",
            "nativeComplexInlineBreak",
            "officeEmbeddedDocBlock",
            "codeBlock",
            "officeNoteBodyMarkers",
        ]
        .into_iter()
        .any(|key| !get(metadata, key).is_null())
    {
        return Err(invalid("whole revisions require ordinary body paragraphs"));
    }
    get(block, "runs")
        .as_array()
        .map(Vec::as_slice)
        .ok_or_else(|| invalid("missing paragraph runs"))
}

fn paragraph_block_id(block: &Value) -> Result<&str, ExportError> {
    get(block, "id")
        .as_str()
        .filter(|id| !id.is_empty())
        .ok_or_else(|| invalid("missing paragraph ID"))
}

impl ParagraphRevision {
    pub(super) fn take_children(&mut self) -> Result<Vec<Revision>, ExportError> {
        if self.children.is_empty() {
            return Ok(Vec::new());
        }
        let block = self
            .block
            .as_ref()
            .filter(|_| self.kind == Kind::Deletion)
            .ok_or_else(|| invalid("only a removed paragraph can own archived inline revisions"))?;
        let id = paragraph_block_id(block)?;
        if self.children.iter().any(|change| change.block_id != id) {
            return Err(invalid(
                "archived inline revision belongs to another paragraph",
            ));
        }
        Ok(mem::take(&mut self.children))
    }
}

impl Plan {
    pub(super) fn add(
        &mut self,
        revision: ParagraphRevision,
        mark_id: u32,
        removed_units: &mut usize,
    ) -> Result<String, ExportError> {
        let id = match (
            revision.kind,
            revision.block_id,
            revision.block,
            revision.before_block_id,
        ) {
            (Kind::Insertion, Some(id), None, None) if !id.is_empty() => id,
            (Kind::Deletion, None, Some(block), Some(before)) if !before.is_empty() => {
                let id = paragraph_block_id(&block)?.to_owned();
                for run in supported_runs(&block)? {
                    *removed_units += ordinary_text(run)?.encode_utf16().count();
                }
                self.deleted_ids.insert(id.clone());
                self.deleted.entry(before).or_default().push(block);
                id
            }
            _ => return Err(invalid("invalid paragraph revision owner")),
        };
        let mark = Mark {
            id: mark_id,
            kind: revision.kind,
            author: revision.author,
            source_author_id: revision.source_author_id,
            date: revision.date,
        };
        if self.marks.insert(id.clone(), mark).is_some() {
            return Err(invalid("duplicate paragraph owner"));
        }
        Ok(id)
    }

    fn expand_blocks(
        &mut self,
        blocks: &mut Vec<Value>,
        seen: &mut HashSet<String>,
    ) -> Result<(), ExportError> {
        let affected = blocks.iter().any(|block| {
            get(block, "id")
                .as_str()
                .is_some_and(|id| self.marks.contains_key(id) || self.deleted.contains_key(id))
        });
        if !affected {
            return Ok(());
        }
        let last = blocks.last().ok_or_else(|| invalid("empty body"))?;
        if self.marks.contains_key(paragraph_block_id(last)?) {
            return Err(invalid("a revised mark cannot be the final body mark"));
        }
        let mut output = Vec::with_capacity(blocks.len() + self.deleted_ids.len());
        for block in mem::take(blocks) {
            let id = paragraph_block_id(&block)?;
            if self.deleted_ids.contains(id) || !seen.insert(id.to_owned()) {
                return Err(invalid("duplicate live or deleted body paragraph"));
            }
            if self.marks.contains_key(id) {
                for run in supported_runs(&block)? {
                    ordinary_text(run)?;
                }
            }
            if let Some(deleted) = self.deleted.remove(id) {
                output.extend(deleted);
            }
            output.push(block);
        }
        for (index, block) in output.iter().enumerate() {
            if self.marks.contains_key(paragraph_block_id(block)?) {
                let successor = output
                    .get(index + 1)
                    .ok_or_else(|| invalid("a revised mark needs a surviving successor"))?;
                supported_runs(successor)?;
            }
        }
        *blocks = output;
        Ok(())
    }

    /// Only the writer projection sees deleted paragraphs. A stable ID resolves
    /// to one actual body/story owner; linked display replicas are not expanded.
    pub(super) fn expand(&mut self, model: &mut Value) -> Result<(), ExportError> {
        if self.marks.is_empty() {
            return Ok(());
        }
        let mut seen = HashSet::new();
        let blocks = model
            .get_mut("blocks")
            .and_then(Value::as_array_mut)
            .ok_or_else(|| invalid("missing body"))?;
        self.expand_blocks(blocks, &mut seen)?;
        if let Some(sections) = model
            .get_mut("sectionHeaderFooters")
            .and_then(Value::as_object_mut)
        {
            for section in sections.values_mut() {
                if let Some(stories) = section
                    .get_mut("storyContent")
                    .and_then(Value::as_object_mut)
                {
                    for story in stories.values_mut() {
                        if let Some(blocks) = story.get_mut("blocks").and_then(Value::as_array_mut)
                        {
                            self.expand_blocks(blocks, &mut seen)?;
                        }
                    }
                }
            }
        }
        for key in ["footnotes", "endnotes"] {
            if let Some(notes) = model.get_mut(key).and_then(Value::as_object_mut) {
                for note in notes.values_mut() {
                    if let Some(blocks) = note
                        .get_mut("content")
                        .and_then(|content| content.get_mut("blocks"))
                        .and_then(Value::as_array_mut)
                    {
                        self.expand_blocks(blocks, &mut seen)?;
                    }
                }
            }
        }
        if let Some(settings) = model.get_mut("noteSettings").and_then(Value::as_object_mut) {
            for settings in settings.values_mut().filter_map(Value::as_object_mut) {
                for content in settings.values_mut() {
                    if let Some(blocks) = content.get_mut("blocks").and_then(Value::as_array_mut) {
                        self.expand_blocks(blocks, &mut seen)?;
                    }
                }
                if let Some(contents) = settings
                    .get_mut("metadata")
                    .and_then(|value| value.get_mut("officeDormantNoteDecorations"))
                    .and_then(|value| value.get_mut("contents"))
                    .and_then(Value::as_array_mut)
                {
                    for content in contents {
                        if let Some(blocks) =
                            content.get_mut("blocks").and_then(Value::as_array_mut)
                        {
                            self.expand_blocks(blocks, &mut seen)?;
                        }
                    }
                }
            }
        }
        if !self.deleted.is_empty()
            || self
                .marks
                .keys()
                .any(|id| !seen.contains(id) && !self.deleted_ids.contains(id))
        {
            return Err(invalid("the revised paragraph or its successor is missing"));
        }
        Ok(())
    }

    pub(super) fn needs_block(&self, id: &str) -> bool {
        self.marks.contains_key(id)
    }

    pub(super) fn is_deleted(&self, id: &str) -> bool {
        self.deleted_ids.contains(id)
    }

    pub(super) fn take(&mut self, id: &str) -> Option<Mark> {
        self.marks.remove(id)
    }

    pub(super) fn is_consumed(&self) -> bool {
        self.marks.is_empty()
    }
}

fn ordinary_text(run: &Value) -> Result<&str, ExportError> {
    let metadata = get(run, "metadata");
    if !get(run, "href").is_null()
        || [
            "link",
            "footnoteId",
            "endnoteId",
            "univerBodyCustomBlock",
            "univerBodyDrawingSource",
            "univerBodyHyperlinkSource",
        ]
        .into_iter()
        .any(|key| !get(metadata, key).is_null())
    {
        return Err(invalid("revision run contains a relationship or anchor"));
    }
    deleted_text(run).ok_or_else(|| invalid("unsupported content in a revised paragraph"))
}

pub(super) struct Mark {
    id: u32,
    kind: Kind,
    author: String,
    source_author_id: Option<String>,
    date: Option<String>,
}

impl Mark {
    fn tag(&self) -> &str {
        if self.kind == Kind::Insertion {
            "ins"
        } else {
            "del"
        }
    }

    // ONLYOFFICE x2t core 17bd0351, DocxFormat/Logic/{ParagraphProperty,
    // RunProperty}.cpp: pPr owns the end-mark rPr; its ins/del is separate
    // from ins/del elements wrapping the actual runs in the paragraph.
    pub(super) fn properties(&self, properties: &str) -> Result<String, ExportError> {
        let mut host = source_xml::parse_xml(
            &format!("<w:p {CONTENT_NAMESPACES}>{properties}</w:p>"),
            false,
        )
        .map_err(ExportError::invalid)?;
        let Some(Content::Element(ppr)) = host.content.first_mut() else {
            return Err(invalid("missing w:pPr"));
        };
        if !ppr.is_word("pPr") {
            return Err(invalid("invalid w:pPr"));
        }
        let mut change = Element::word(self.tag());
        change.set_word_attribute("id", self.id.to_string());
        change.set_word_attribute("author", self.author.as_str());
        if let Some(date) = self.date.as_deref().filter(|date| !date.is_empty()) {
            change.set_word_attribute("date", date);
        }
        if let Some(id) = self.source_author_id.as_ref() {
            change.attributes.push(Attribute {
                name: "oouserid".into(),
                namespace: String::new(),
                local: "oouserid".into(),
                value: id.clone(),
            });
        }
        for content in &mut ppr.content {
            if let Content::Element(mark) = content {
                if mark.is_word("rPr") {
                    if mark.child("ins").is_some() || mark.child("del").is_some() {
                        return Err(invalid("paragraph mark is already revised"));
                    }
                    let index = mark.content.iter().position(|child| matches!(child, Content::Element(child) if child.is_word("rPrChange"))).unwrap_or(mark.content.len());
                    mark.content.insert(index, Content::Element(change));
                    return Ok(ppr.render(None));
                }
            }
        }
        let index = ppr.content.iter().position(|child| matches!(child, Content::Element(child) if child.is_word("sectPr") || child.is_word("pPrChange"))).unwrap_or(ppr.content.len());
        let mut mark = Element::word("rPr");
        mark.content.push(Content::Element(change));
        ppr.content.insert(index, Content::Element(mark));
        Ok(ppr.render(None))
    }

    pub(super) fn content(&self, runs: &[Value], xml: String) -> Result<String, ExportError> {
        let mut nonempty = false;
        for run in runs {
            nonempty |= !ordinary_text(run)?.is_empty();
        }
        let mut native =
            source_xml::parse_xml(&format!("<w:p {CONTENT_NAMESPACES}>{xml}</w:p>"), false)
                .map_err(ExportError::invalid)?;
        // ONLYOFFICE x2t 17bd0351, Logic/Annotations.cpp CIns/CDel, retains
        // independent child owners. A child insertion keeps its own w:t.
        let mut nested = false;
        let mut deleted_content = String::new();
        for content in &mut native.content {
            let Content::Element(child) = content else {
                continue;
            };
            if child.is_word("r") && ordinary_native_run(child, false) {
                if self.kind == Kind::Deletion {
                    for content in &mut child.content {
                        if let Content::Element(text) = content {
                            if text.is_word("t") {
                                text.local = "delText".into();
                                text.name = "w:delText".into();
                            }
                        }
                    }
                    deleted_content.push_str(&child.render(None));
                }
                continue;
            }
            if !(child.is_word("ins") || child.is_word("del"))
                || child.children().next().is_none()
                || child
                    .children()
                    .any(|run| !ordinary_native_run(run, child.is_word("del")))
            {
                return Err(invalid("revision content includes a non-text owner"));
            }
            nested = true;
            if self.kind == Kind::Deletion {
                deleted_content.push_str(&child.render(None));
            }
        }
        if !nonempty && !nested {
            return Ok(xml);
        }
        let tag = self.tag();
        let date = self
            .date
            .as_deref()
            .filter(|value| !value.is_empty())
            .map_or_else(String::new, |value| {
                format!(r#" w:date="{}""#, xml_attribute(value))
            });
        let source_author = source_author_attribute(self.source_author_id.as_deref());
        let xml = if self.kind == Kind::Deletion {
            deleted_content
        } else {
            xml
        };
        Ok(format!(
            r#"<w:{tag} w:id="{}" w:author="{}"{date}{source_author}>{xml}</w:{tag}>"#,
            self.id + 1,
            xml_attribute(&self.author)
        ))
    }
}

fn ordinary_native_run(run: &Element, deleted: bool) -> bool {
    run.is_word("r")
        && run.children().all(|child| {
            if child.is_word("rPr") {
                return !child.children().any(|property| {
                    ["ins", "del", "rPrChange"]
                        .iter()
                        .any(|tag| property.is_word(tag))
                });
            }
            child.children().next().is_none()
                && [
                    if deleted { "delText" } else { "t" },
                    "tab",
                    "br",
                    "noBreakHyphen",
                    "softHyphen",
                ]
                .iter()
                .any(|tag| child.is_word(tag))
        })
}
