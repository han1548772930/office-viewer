//! Dormant stories remain current native parts. Only their host association is
//! stored here; text, ranges and caches are read from those native parts.
use std::collections::BTreeSet;
use serde::{Deserialize, Serialize};
use crate::{chart_xml, document_bookmarks::valid_identity, document_custom_xml};

pub const SOURCE_PART: &str = "customXml/office-story-owners.xml";
pub const SOURCE_NAMESPACE: &str = "urn:office-studio:document-story-owners:1";
pub const MAX_SOURCE_BYTES: usize = 4 * 1024 * 1024;
pub const MAX_OWNERS: usize = 100_000;

#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct StoryOwner {
    pub section_id: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub boundary_paragraph_id: Option<String>,
    pub story: String,
    pub part_name: String,
    pub relationship_id: String,
}

pub fn valid_paragraph_id(value: &str) -> bool {
    value.len() == 8 && value.bytes().all(|byte| byte.is_ascii_hexdigit())
        && u32::from_str_radix(value,16).is_ok_and(|value| value != 0)
}

pub fn validate(owners: &[StoryOwner]) -> Result<(), String> {
    if owners.len() > MAX_OWNERS { return Err("DOCX_STORY_OWNER_LIMIT: more than 100000 stored story owners".into()); }
    let mut hosts = BTreeSet::new(); let mut parts = BTreeSet::new(); let mut relationships = BTreeSet::new();
    for owner in owners {
        if !valid_identity(&owner.section_id) || !valid_identity(&owner.relationship_id)
            || owner.boundary_paragraph_id.as_deref().is_some_and(|id| !valid_paragraph_id(id))
            || (owner.section_id == "first") != owner.boundary_paragraph_id.is_none()
            || !["header","footer","firstPageHeader","firstPageFooter","evenPageHeader","evenPageFooter"].contains(&owner.story.as_str())
            || document_custom_xml::zip_part_name(&owner.part_name).is_err()
            || !owner.part_name.starts_with("word/") || !owner.part_name.ends_with(".xml")
            || !hosts.insert((owner.boundary_paragraph_id.as_ref().map(|id|id.to_uppercase()),owner.story.clone()))
            || !parts.insert(owner.part_name.clone()) || !relationships.insert(owner.relationship_id.clone()) {
            return Err("DOCX_STORY_OWNER_INVALID: invalid or duplicate story association".into());
        }
    }
    Ok(())
}

pub fn read(xml: &str) -> Result<Vec<StoryOwner>, String> {
    if xml.len() > MAX_SOURCE_BYTES { return Err("DOCX_STORY_OWNER_LIMIT: association source exceeds 4 MiB".into()); }
    let root = chart_xml::parse(xml)?;
    if root.name != "stories" || root.namespace.as_deref() != Some(SOURCE_NAMESPACE) || root.attrs.get("version").map(String::as_str) != Some("1") {
        return Err("DOCX_STORY_OWNER_INVALID: unexpected namespace/root/version".into());
    }
    let owners = root.children.iter().map(|node| {
        if node.name != "story" || node.namespace != root.namespace || !node.children.is_empty() { return Err("DOCX_STORY_OWNER_INVALID: unexpected association entry".into()); }
        serde_json::from_str(&node.text).map_err(|error|format!("DOCX_STORY_OWNER_INVALID: {error}"))
    }).collect::<Result<Vec<_>,String>>()?;
    validate(&owners)?; Ok(owners)
}

pub fn write(owners: &[StoryOwner]) -> Result<String,String> {
    validate(owners)?;
    let mut body = String::new();
    for owner in owners {
        let json = crate::xml_json::text(owner).map_err(|error|error.to_string())?;
        body.push_str(&format!("<story>{}</story>",quick_xml::escape::escape(&json)));
    }
    let result = format!("<?xml version=\"1.0\" encoding=\"UTF-8\"?><stories xmlns=\"{SOURCE_NAMESPACE}\" version=\"1\">{body}</stories>");
    if result.len() > MAX_SOURCE_BYTES { return Err("DOCX_STORY_OWNER_LIMIT: escaped associations exceed 4 MiB".into()); }
    Ok(result)
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn associations_contain_no_stale_story_text_or_bookmark_ranges() {
        let owner = StoryOwner {section_id:"second".into(),boundary_paragraph_id:Some("0AB12CD3".into()),story:"header".into(),
            part_name:"word/headerDormant1.xml".into(),relationship_id:"rId20".into()};
        let xml = write(&[owner]).unwrap(); assert_eq!(read(&xml).unwrap()[0].story,"header");
        for field in ["text","blocks","startOffset","endOffset"] { assert!(!xml.contains(field)); }
        let unknown = format!("<stories xmlns=\"{SOURCE_NAMESPACE}\" version=\"1\"><story>{}</story></stories>",
            quick_xml::escape::escape(r#"{"sectionId":"first","story":"header","partName":"word/headerDormant1.xml","relationshipId":"rId20","text":"old"}"#));
        assert!(read(&unknown).is_err());
    }
}
