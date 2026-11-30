//! Persistence for an Office workbench embed's author identity.

use serde::{Deserialize, Serialize};
use serde_json::Value;

use crate::conditional_format_xml::{self as xml, Element};

pub const NAMESPACE: &str = "urn:office-studio:embed:1";
pub const DOCX_RELATIONSHIP: &str = "urn:office-studio:relationships:embed-anchors:1";
pub const DOCX_TARGET: &str = "officeStudioEmbeds.xml";
pub const DOCX_PART: &str = "word/officeStudioEmbeds.xml";
pub const DOCX_CONTENT_TYPE: &str = "application/vnd.office-studio.embed-anchors+xml";
pub const BOOKMARK_PREFIX: &str = "office_embed_v1_";
pub const SHEET_DRAWING_KEY: &str = "officeEmbeddedSheetDrawing";

/// Server identity carried by an Office paragraph, worksheet tab, or drawing.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct EmbeddedAnchor {
    version: u8,
    child_id: String,
    embedding_id: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    parent_unit_id: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    display_target: Option<DisplayTarget>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct DisplayTarget {
    sub_unit_id: String,
}

impl EmbeddedAnchor {
    /// Reads the optional author payload from host metadata.
    pub fn from_metadata(metadata: &Value, key: &str) -> Result<Option<Self>, String> {
        metadata.get(key).map(Self::from_value).transpose()
    }

    fn from_value(value: &Value) -> Result<Self, String> {
        let anchor: Self =
            serde_json::from_value(value.clone()).map_err(|error| error.to_string())?;
        anchor.validate()?;
        Ok(anchor)
    }

    fn validate(&self) -> Result<(), String> {
        let ids = [&self.embedding_id, &self.child_id]
            .into_iter()
            .chain(&self.parent_unit_id)
            .chain(
                self.display_target
                    .as_ref()
                    .map(|target| &target.sub_unit_id),
            );
        if self.version != 1
            || ids.into_iter().any(|id| {
                id.trim().is_empty() || id.len() > 256 || id.chars().any(char::is_control)
            })
        {
            return Err("An Office embed has an invalid identity or version.".into());
        }
        Ok(())
    }

    /// Renders a namespaced XML element. The optional marker is an actual native Word bookmark.
    pub fn element(&self, marker: Option<&str>) -> String {
        let marker = marker.map_or(String::new(), |value| {
            format!(" marker=\"{}\"", xml::escape(value))
        });
        let child = xml::escape(&self.child_id);
        let embedding = xml::escape(&self.embedding_id);
        let parent = self.parent_unit_id.as_ref().map_or(String::new(), |id| {
            format!(" parentUnitId=\"{}\"", xml::escape(id))
        });
        let target = self
            .display_target
            .as_ref()
            .map_or(String::new(), |target| {
                format!(" subUnitId=\"{}\"", xml::escape(&target.sub_unit_id))
            });
        format!(
            "<ov:anchor xmlns:ov=\"{NAMESPACE}\"{marker} childId=\"{child}\" embeddingId=\"{embedding}\"{parent}{target}/>"
        )
    }

    /// Reads one namespaced anchor element from a package or DrawingML extension.
    pub fn from_element(element: &Element) -> Result<Self, String> {
        if !element.is(NAMESPACE, "anchor") || !element.children.is_empty() {
            return Err("Unknown Office embed anchor element.".into());
        }
        let anchor = Self {
            version: 1,
            child_id: element
                .attribute_ns("", "childId")
                .unwrap_or_default()
                .to_owned(),
            embedding_id: element
                .attribute_ns("", "embeddingId")
                .unwrap_or_default()
                .to_owned(),
            parent_unit_id: element.attribute_ns("", "parentUnitId").map(str::to_owned),
            display_target: element.attribute_ns("", "subUnitId").map(|sub_unit_id| {
                DisplayTarget {
                    sub_unit_id: sub_unit_id.to_owned(),
                }
            }),
        };
        anchor.validate()?;
        Ok(anchor)
    }

    /// Serializes the local, non-formula data for transport in worksheet-scoped names.
    pub fn worksheet_payload(&self) -> Result<Vec<u8>, String> {
        serde_json::to_vec(self).map_err(|error| error.to_string())
    }
}
