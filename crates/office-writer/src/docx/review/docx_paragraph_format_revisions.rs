//! Native pPrChange owns the previous paragraph property set, not its text.

use std::collections::HashMap;

use serde::Deserialize;
use serde_json::Value;

use super::source_xml;
use super::source_xml::Attribute;
use super::source_xml::Content;
use super::source_xml::Element;
use crate::ExportError;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct Revision {
    pub(super) id: String,
    kind: String,
    pub(super) block_id: String,
    author: String,
    source_author_id: Option<String>,
    date: Option<String>,
    before: Value,
}

#[derive(Default)]
pub(super) struct Plan {
    owners: HashMap<String, (u32, Revision)>,
}

fn invalid(detail: &str) -> ExportError {
    ExportError::invalid(format!("DOCX_PARAGRAPH_FORMAT_REVISION: {detail}"))
}

impl Plan {
    pub(super) fn add(&mut self, numeric: u32, change: Revision) -> Result<usize, ExportError> {
        let before = &change.before;
        if change.kind != "formatting"
            || change.block_id.is_empty()
            || change.author.len() > 1024
            || change.author.chars().any(char::is_control)
            || change.source_author_id.as_deref().is_some_and(|id| {
                id.trim().is_empty() || id.len() > 1024 || id.chars().any(char::is_control)
            })
            || change
                .date
                .as_deref()
                .is_some_and(|date| date.len() > 64 || date.chars().any(char::is_control))
            || !matches!(before["type"].as_str(), Some("paragraph" | "heading"))
            || !before["style"].is_object()
            || !before["metadata"].is_object()
            || before["level"].as_u64().is_none_or(|level| level > 8)
        {
            return Err(invalid("invalid author, owner or previous properties"));
        }
        let units = change.before.to_string().len();
        if self
            .owners
            .insert(change.block_id.clone(), (numeric, change))
            .is_some()
        {
            return Err(invalid("duplicate paragraph property owner"));
        }
        Ok(units)
    }

    pub(super) fn needs_block(&self, id: &str) -> bool {
        self.owners.contains_key(id)
    }

    pub(super) fn take(&mut self, id: &str) -> Option<(u32, Revision)> {
        self.owners.remove(id)
    }

    pub(super) fn is_consumed(&self) -> bool {
        self.owners.is_empty()
    }
}

impl Revision {
    pub(super) fn previous_block(&self, block: &Value) -> Result<Value, ExportError> {
        let mut previous = block.clone();
        for key in ["type", "level", "style"] {
            previous[key] = self.before[key].clone();
        }
        if previous["metadata"].is_null() {
            previous["metadata"] = serde_json::json!({});
        }
        let metadata = previous["metadata"]
            .as_object_mut()
            .ok_or_else(|| invalid("missing paragraph metadata"))?;
        let before = self.before["metadata"]
            .as_object()
            .ok_or_else(|| invalid("invalid previous metadata"))?;
        const FIELDS: [&str; 11] = [
            "namedStyleType",
            "style",
            "documentParagraphBorderSource",
            "officeParagraphSpacingSource",
            "univerParagraphPaginationResolution",
            "univerBodyParagraphMarkTextStyle",
            "headingCollapsed",
            "officeParagraphStyleBaseline",
            "officeStoryParagraphStyleBaseline",
            "officeParagraphSemanticBaseline",
            "officeStoryParagraphFormatCleared",
        ];
        if before.keys().any(|key| !FIELDS.contains(&key.as_str())) {
            return Err(invalid("unknown previous metadata"));
        }
        for key in FIELDS {
            if let Some(value) = before.get(key) {
                metadata.insert(key.into(), value.clone());
            } else {
                metadata.remove(key);
            }
        }
        set_nested(
            metadata
                .entry("source")
                .or_insert_with(|| serde_json::json!({})),
            "details",
            "sourceFormat",
            self.before.get("sourceFormat"),
        )?;
        set_nested(
            metadata
                .entry("source")
                .or_insert_with(|| serde_json::json!({})),
            "details",
            "officeParagraphTabs",
            self.before.get("nativeTabs"),
        )?;
        let source = metadata
            .get_mut("source")
            .and_then(Value::as_object_mut)
            .ok_or_else(|| invalid("invalid paragraph source owner"))?;
        if let Some(format) = self.before.get("rootSourceFormat") {
            source.insert("sourceFormat".into(), format.clone());
        } else {
            source.remove("sourceFormat");
        }
        set_nested(
            metadata
                .entry("univerBodyParagraphSource")
                .or_insert_with(|| serde_json::json!({})),
            "paragraph",
            "paragraphStyle",
            self.before.get("publicStyle"),
        )?;
        if self.before.get("publicStyle").is_some() {
            previous["metadata"]["univerBodyParagraphSource"]["version"] = serde_json::json!(1);
        }
        Ok(previous)
    }

    /// ONLYOFFICE core 17bd0351 ParagraphProperty.cpp CPPrChange reads and
    /// writes a complete prior pPr with its own author/date/id.
    pub(super) fn properties(
        &self,
        numeric: u32,
        current: &str,
        previous: &str,
    ) -> Result<String, ExportError> {
        let mut current = source_xml::parse_xml(current, false).map_err(ExportError::invalid)?;
        let previous = source_xml::parse_xml(previous, false).map_err(ExportError::invalid)?;
        if !current.is_word("pPr")
            || !previous.is_word("pPr")
            || current.child("pPrChange").is_some()
            || previous.child("pPrChange").is_some()
        {
            return Err(invalid("unmapped or nested source property revision"));
        }
        let mut change = Element::word("pPrChange");
        change.set_word_attribute("id", numeric.to_string());
        change.set_word_attribute("author", self.author.as_str());
        if let Some(id) = self.source_author_id.as_ref() {
            change.attributes.push(Attribute {
                name: "oouserid".into(),
                namespace: String::new(),
                local: "oouserid".into(),
                value: id.clone(),
            });
        }
        if let Some(date) = self.date.as_deref().filter(|date| !date.is_empty()) {
            change.set_word_attribute("date", date);
        }
        change.content.push(Content::Element(previous));
        current.content.push(Content::Element(change));
        Ok(current.render(None))
    }
}

fn set_nested(
    root: &mut Value,
    parent: &str,
    name: &str,
    value: Option<&Value>,
) -> Result<(), ExportError> {
    let root = root
        .as_object_mut()
        .ok_or_else(|| invalid("invalid source property metadata"))?;
    let parent = root
        .entry(parent)
        .or_insert_with(|| serde_json::json!({}))
        .as_object_mut()
        .ok_or_else(|| invalid("invalid source property owner"))?;
    if let Some(value) = value {
        parent.insert(name.into(), value.clone());
    } else {
        parent.remove(name);
    }
    Ok(())
}
