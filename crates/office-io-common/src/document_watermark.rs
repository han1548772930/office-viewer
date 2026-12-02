//! Authored page watermarks and their verified, editable DOCX projections.
use std::collections::{BTreeMap, BTreeSet};
use base64::{engine::general_purpose::STANDARD, Engine as _};
use serde::{Deserialize, Serialize};
use crate::{chart_xml, document_custom_xml, sheet_watermark::{Watermark, serialized_budget}};

pub const NAMESPACE: &str = "urn:office-studio:document-watermark:1";
pub const PART_NAME: &str = "customXml/officeDocumentWatermark.xml";
pub const MAX_MODEL_BYTES: usize = 16 * 1024 * 1024;
pub const MAX_SOURCE_BYTES: usize = 24 * 1024 * 1024;
pub const WORD_NS: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
pub const WORD_DRAWING_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
pub const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(tag = "kind", rename_all = "camelCase", deny_unknown_fields)]
pub enum Scope {
    Document,
    Section { #[serde(rename = "sectionId")] section_id: String },
    Pages { #[serde(rename = "startPage")] start_page: u32, #[serde(rename = "endPage")] end_page: u32 },
}
#[derive(Debug, Clone, Copy, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum Layer { BehindText, InFrontOfText }
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Rule {
    pub id: String, pub scope: Scope, pub layer: Layer, pub watermark: Watermark,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub header_stories: Option<Vec<String>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub placement: Option<Placement>,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all="camelCase",deny_unknown_fields)]
pub struct PositionAxis { pub relative_to:String, pub align:String, pub offset:f64 }
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all="camelCase",deny_unknown_fields)]
pub struct PlacementSource { pub paragraph_index:u32, pub offset:usize,
    #[serde(default,skip_serializing_if="Option::is_none")] pub block_id:Option<String> }
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all="camelCase",deny_unknown_fields)]
pub struct Placement {
    pub width:f64, pub height:f64, pub base_x:f64, pub base_y:f64,
    pub horizontal:PositionAxis, pub vertical:PositionAxis,
    pub mirror_margins:bool, pub gutter:f64, pub gutter_at_top:bool, pub bidi:bool,
    #[serde(default,skip_serializing_if="Option::is_none")] pub source:Option<PlacementSource>,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Author { pub version: u32, pub rules: Vec<Rule> }
fn fail(message: &str) -> String { format!("DOCX_WATERMARK_INVALID: {message}") }
fn valid_id(id: &str) -> bool { !id.trim().is_empty() && id.encode_utf16().count() <= 512 && !id.chars().any(|ch| ch <= '\u{1f}' || ch == '\u{7f}') }
fn signature(value: &str) -> bool { value.len() == 16 && value.bytes().all(|byte| byte.is_ascii_digit() || (b'a'..=b'f').contains(&byte)) }
impl Author {
    pub fn validate(&self) -> Result<(), String> {
        serialized_budget(self, MAX_MODEL_BYTES)?;
        if self.version != 1 || self.rules.len() > 256 { return Err(fail("invalid author version or rule count")); }
        let mut ids = BTreeSet::new();
        for rule in &self.rules {
            if !valid_id(&rule.id) || !ids.insert(&rule.id) { return Err(fail("invalid or repeated author identity")); }
            if let Some(stories) = &rule.header_stories {
                let mut seen = BTreeSet::new();
                if stories.is_empty() || stories.len() > 3 || stories.iter().any(|story|
                    !["header", "firstPageHeader", "evenPageHeader"].contains(&story.as_str()) || !seen.insert(story)) {
                    return Err(fail("invalid or repeated header story"));
                }
            }
            match &rule.scope {
                Scope::Section { section_id } if !valid_id(section_id) => return Err(fail("invalid section identity")),
                Scope::Pages { start_page, end_page } if *start_page == 0 || start_page > end_page || *end_page > 40_000 => return Err(fail("invalid physical page scope")),
                _ => {},
            }
            rule.watermark.validate()?;
            if let Some(placement)=&rule.placement {
                if ![placement.width,placement.height].iter().all(|value|value.is_finite() && (1.0..=100_000.0).contains(value))
                    || ![placement.base_x,placement.base_y].iter().all(|value|value.is_finite() && value.abs()<=100_000.0)
                    || !placement.gutter.is_finite() || !(0.0..=100_000.0).contains(&placement.gutter) { return Err(fail("native placement geometry")); }
                for (axis,horizontal) in [(&placement.horizontal,true),(&placement.vertical,false)] {
                    let bases: &[&str]=if horizontal { &["page","margin","leftMargin","rightMargin","insideMargin","outsideMargin","column","character"] }
                        else { &["page","margin","topMargin","bottomMargin","insideMargin","outsideMargin","paragraph","line"] };
                    if !bases.contains(&axis.relative_to.as_str()) || !["absolute","start","center","end","inside","outside"].contains(&axis.align.as_str())
                        || !axis.offset.is_finite() || axis.offset.abs()>100_000.0 { return Err(fail("native placement axis")); }
                    if ["column","character","paragraph","line"].contains(&axis.relative_to.as_str()) && placement.source.is_none() { return Err(fail("native placement source")); }
                }
                if placement.source.as_ref().is_some_and(|source|source.paragraph_index>1_000_000 || source.offset>1_000_000
                    || source.block_id.as_ref().is_some_and(|id|!valid_id(id))) { return Err(fail("native placement source address")); }
            }
        }
        Ok(())
    }
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Projection {
    pub rule_id: String,
    pub part_name: String,
    pub drawing_id: String,
    pub relationship_id: String,
    pub native_signature: String,
    pub media_signature: String,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct StoryAssociation {
    pub part_name: String, pub section_index: u32, pub story: String,
    pub linked_to_previous: bool, pub content_signature: String,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Source {
    pub version: u32,
    pub author: Author,
    pub section_indices: BTreeMap<String, u32>,
    pub projections: Vec<Projection>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub story_associations: Vec<StoryAssociation>,
    /// Physical-page scopes may be restored only while current native body,
    /// section geometry and notes still have these layout inputs.
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    pub physical_layout_sources: BTreeMap<String, String>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub page_flows: Vec<crate::document_watermark_page_flow::PageFlow>,
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    pub page_flow_dependencies: BTreeMap<String, String>,
    /// These objects remain authored source until a faithful native placement
    /// is available. A writer must report each such scope, never claim output.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub unprojected_rules: Vec<String>,
}
impl Source {
    pub fn validate(&self) -> Result<(), String> {
        self.author.validate()?;
        if self.version != 1 || self.projections.len() > 4096 { return Err(fail("invalid source version or projection budget")); }
        let ids = self.author.rules.iter().map(|rule| rule.id.as_str()).collect::<BTreeSet<_>>();
        if self.section_indices.iter().any(|(id, index)| !ids.contains(id.as_str()) || *index >= 40_000)
            || self.unprojected_rules.len() > 256 || self.unprojected_rules.iter().any(|id| !ids.contains(id.as_str())) { return Err(fail("invalid source section/scope mapping")); }
        let mut drawings = BTreeSet::new();
        for projection in &self.projections {
            document_custom_xml::canonical_part_name(&projection.part_name)?;
            if !ids.contains(projection.rule_id.as_str()) || !valid_id(&projection.drawing_id) || !valid_id(&projection.relationship_id)
                || !signature(&projection.native_signature) || !signature(&projection.media_signature)
                || !drawings.insert((document_custom_xml::part_name_key(&projection.part_name)?, &projection.drawing_id)) { return Err(fail("invalid or repeated native projection")); }
        }
        let mut stories = BTreeSet::new();
        if self.story_associations.len() > 4096 { return Err(fail("story association budget")); }
        for story in &self.story_associations {
            document_custom_xml::canonical_part_name(&story.part_name)?;
            if story.section_index >= 40_000 || story.section_index == 0 && story.linked_to_previous || !["header", "firstPageHeader", "evenPageHeader"].contains(&story.story.as_str())
                || !signature(&story.content_signature) || !stories.insert((story.section_index, &story.story)) { return Err(fail("native story association")); }
        }
        if self.physical_layout_sources.len() > 4 { return Err(fail("physical layout source budget")); }
        for (part, signature_value) in &self.physical_layout_sources {
            document_custom_xml::canonical_part_name(part)?;
            if !signature(signature_value) { return Err(fail("physical layout source identity")); }
        }
        crate::document_watermark_page_flow::validate(&self.page_flows, &self.page_flow_dependencies)?;
        let mut derived = BTreeSet::new();
        for flow in &self.page_flows {
            let part = document_custom_xml::part_name_key(&flow.part_name)?;
            for id in &flow.derived_drawing_ids {
                if !derived.insert((&flow.part_name, id)) || !self.projections.iter().any(|projection| projection.drawing_id == *id
                    && document_custom_xml::part_name_key(&projection.part_name).is_ok_and(|owner| owner == part)) { return Err(fail("derived page-flow drawing proof")); }
            }
        }
        serialized_budget(self, MAX_MODEL_BYTES + 1024 * 1024)
    }
    pub fn to_xml(&self) -> Result<String, String> {
        self.validate()?;
        let bytes = serde_json::to_vec(self).map_err(|error| fail(&error.to_string()))?;
        let result = format!("<documentWatermarks xmlns=\"{NAMESPACE}\" version=\"1\" encoding=\"base64\">{}</documentWatermarks>", STANDARD.encode(bytes));
        if result.len() > MAX_SOURCE_BYTES { return Err(fail("source XML exceeds 24 MiB")); }
        Ok(result)
    }
    pub fn from_xml(xml: &str) -> Result<Self, String> {
        if xml.len() > MAX_SOURCE_BYTES { return Err(fail("source XML exceeds 24 MiB")); }
        // The shared chart tree admits at most 16 MiB, so parse this simple
        // source envelope with the bounded streaming XML root classifier.
        let (name, namespace) = document_custom_xml::xml_root_identity(xml)?;
        if name != "documentWatermarks" || namespace.as_deref() != Some(NAMESPACE) { return Err(fail("source root identity")); }
        use quick_xml::{NsReader, XmlVersion, events::Event};
        let mut reader = NsReader::from_str(xml);
        let mut opened = false; let mut closed = false; let mut text = String::new();
        loop {
            match reader.read_event().map_err(|error| fail(&error.to_string()))? {
                Event::Start(tag) if !opened && !closed => {
                    let mut values = BTreeMap::new();
                    for attribute in tag.attributes() {
                        let attribute = attribute.map_err(|error| fail(&error.to_string()))?;
                        let name = attribute.key.as_ref();
                        if name == "xmlns" || name.starts_with("xmlns:") { continue; }
                        if !["version", "encoding"].contains(&name) || values.contains_key(name) { return Err(fail("source attributes")); }
                        values.insert(name.to_owned(), attribute.normalized_value(XmlVersion::Implicit1_0).map_err(|error| fail(&error.to_string()))?.into_owned());
                    }
                    if values.get("version").map(String::as_str) != Some("1") || values.get("encoding").map(String::as_str) != Some("base64") { return Err(fail("source encoding")); }
                    opened = true;
                },
                Event::Text(value) if opened => text.push_str(&value.xml_content(XmlVersion::Implicit1_0)),
                Event::Text(value) if value.xml_content(XmlVersion::Implicit1_0).trim().is_empty() => {},
                Event::End(_) if opened => { opened = false; closed = true; },
                Event::Decl(_) | Event::Comment(_) => {},
                Event::Eof => break,
                _ => return Err(fail("source content")),
            }
        }
        if opened || !closed || text.len() / 4 * 3 > MAX_MODEL_BYTES + 1024 * 1024 + 2 { return Err(fail("source JSON budget")); }
        let bytes = STANDARD.decode(text).map_err(|error| fail(&error.to_string()))?;
        let source: Self = serde_json::from_slice(&bytes).map_err(|error| fail(&error.to_string()))?;
        source.validate()?; Ok(source)
    }
}
pub fn drawing_identity(node: &chart_xml::Node) -> Option<(&str, &str)> {
    if node.name != "drawing" || node.namespace.as_deref() != Some(WORD_NS) { return None; }
    let anchors = node.children.iter().filter(|node| node.name == "anchor" && node.namespace.as_deref() == Some(WORD_DRAWING_NS)).collect::<Vec<_>>();
    if anchors.len() != 1 { return None; }
    let properties = anchors[0].children.iter().filter(|node| node.name == "docPr" && node.namespace.as_deref() == Some(WORD_DRAWING_NS)).collect::<Vec<_>>();
    let images = node.descendants("blip").into_iter().filter(|node| node.namespace.as_deref() == Some(chart_xml::DRAWING_NS)).collect::<Vec<_>>();
    if properties.len() != 1 || images.len() != 1 { return None; }
    Some((properties[0].attribute_ns("", "id")?, images[0].attribute_ns(REL_NS, "embed")?))
}
/// Namespace/prefix independent structural identity. Unlike chart freshness,
/// no extension or cached subtree is ignored for a page drawing or story.
pub fn native_signature(root: &chart_xml::Node) -> String {
    fn feed(hash: &mut u64, value: &[u8]) {
        for byte in (value.len() as u64).to_le_bytes().iter().chain(value) { *hash ^= u64::from(*byte); *hash = hash.wrapping_mul(0x100000001b3); }
    }
    let mut hash = 0xcbf29ce484222325u64;
    let mut stack = vec![(root, false)];
    while let Some((node, close)) = stack.pop() {
        feed(&mut hash, if close { b"end" } else { b"start" });
        feed(&mut hash, node.namespace.as_deref().unwrap_or("").as_bytes()); feed(&mut hash, node.name.as_bytes());
        if close { continue; }
        for (namespace, attributes) in &node.expanded_attrs { for (key, value) in attributes {
            feed(&mut hash, namespace.as_bytes()); feed(&mut hash, key.as_bytes()); feed(&mut hash, value.as_bytes());
        } }
        if !node.text.trim().is_empty() || node.namespace.as_deref() == Some(WORD_NS) && matches!(node.name.as_str(), "t" | "instrText" | "delText")
            || node.namespace.as_deref() == Some(chart_xml::DRAWING_NS) && node.name == "t" { feed(&mut hash, node.text.as_bytes()); }
        stack.push((node, true)); stack.extend(node.children.iter().rev().map(|node| (node, false)));
    }
    format!("{hash:016x}")
}
/// Remove only already-verified authored drawings before comparing layout
/// input. Native body text, sections, fields, note IDs and source geometry all
/// remain in this signature; stale physical scopes cannot override Office edits.
pub fn layout_source_signature(root: &chart_xml::Node, projections: &[Projection]) -> String {
    fn clear(node: &mut chart_xml::Node, proofs: &BTreeSet<(&str, &str, &str)>) {
        node.children.retain(|child| {
            if let Some((id, relationship)) = drawing_identity(child) { return !proofs.contains(&(id, relationship, native_signature(child).as_str())); }
            if child.name == "r" && child.namespace.as_deref() == Some(WORD_NS) && child.children.len() == 1 && child.attrs.is_empty() && child.text.is_empty() {
                let drawing = &child.children[0];
                if let Some((id, relationship)) = drawing_identity(drawing) { return !proofs.contains(&(id, relationship, native_signature(drawing).as_str())); }
            }
            true
        });
        for child in &mut node.children { clear(child, proofs); }
    }
    let proofs = projections.iter().map(|proof| (proof.drawing_id.as_str(), proof.relationship_id.as_str(), proof.native_signature.as_str())).collect();
    let mut normalized = root.clone(); clear(&mut normalized, &proofs); native_signature(&normalized)
}
