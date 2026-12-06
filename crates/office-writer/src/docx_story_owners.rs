use super::{WriteContext, get};
use crate::ExportError;
use office_io_common::document_story_owners::{self as contract, StoryOwner};
use serde_json::Value;
use std::collections::{BTreeSet, HashMap};

#[derive(Default)]
pub(super) struct Plan {
    paragraph_ids: HashMap<String, String>,
    owners: Vec<StoryOwner>,
    next_part: usize,
}

impl Plan {
    pub fn new(blocks: &[Value]) -> Result<Self, ExportError> {
        let mut result = Self {
            next_part: 1,
            ..Default::default()
        };
        let mut used = BTreeSet::new();
        for block in blocks
            .iter()
            .filter(|block| get(block, "type").as_str() == Some("sectionBreak"))
        {
            let id = get(block, "id")
                .as_str()
                .filter(|id| !id.is_empty())
                .ok_or_else(|| {
                    ExportError::invalid(
                        "DOCX story section boundary needs an actual block identity",
                    )
                })?;
            let mut native = id.bytes().fold(0x811c9dc5u32, |hash, byte| {
                (hash ^ u32::from(byte)).wrapping_mul(0x1000193)
            }) & 0x7fffffff;
            native = native.max(1);
            while !used.insert(native) {
                native = native
                    .checked_add(1)
                    .filter(|id| *id <= 0x7fffffff)
                    .ok_or_else(|| {
                        ExportError::invalid(
                            "DOCX section paragraph identities exceed the native range",
                        )
                    })?;
            }
            if result
                .paragraph_ids
                .insert(id.into(), format!("{native:08X}"))
                .is_some()
            {
                return Err(ExportError::invalid(
                    "DOCX section boundary identities are duplicated",
                ));
            }
        }
        Ok(result)
    }
    pub fn paragraph_id(&self, block: &str) -> Option<&str> {
        self.paragraph_ids.get(block).map(String::as_str)
    }
    pub fn part_name(&mut self, story: &str) -> Result<String, ExportError> {
        let number = self.next_part;
        self.next_part = number
            .checked_add(1)
            .ok_or_else(|| ExportError::invalid("DOCX dormant story part allocation overflow"))?;
        Ok(format!("word/{story}Dormant{number}.xml"))
    }
    pub fn record(
        &mut self,
        section: &str,
        story: &str,
        part: String,
        relationship: String,
    ) -> Result<(), ExportError> {
        let boundary = if section == "first" {
            None
        } else {
            Some(
                self.paragraph_id(section)
                    .ok_or_else(|| {
                        ExportError::invalid("DOCX dormant story has no actual section boundary")
                    })?
                    .into(),
            )
        };
        self.owners.push(StoryOwner {
            section_id: section.into(),
            boundary_paragraph_id: boundary,
            story: story.into(),
            part_name: part,
            relationship_id: relationship,
        });
        Ok(())
    }
    pub fn write(&self, context: &mut WriteContext<'_>) -> Result<(), ExportError> {
        if self.owners.is_empty() {
            return Ok(());
        }
        context.package.add_xml(
            contract::SOURCE_PART,
            "application/xml",
            contract::write(&self.owners).map_err(ExportError::invalid)?,
        )?;
        context.with_relationship_owner("word/document.xml", |context| {
            context
                .relationship(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml",
                    "../customXml/office-story-owners.xml",
                    false,
                )
                .map(|_| ())
        })
    }
}
