//! Bounded OPC dependency closure for actual Word drawings. The editable native
//! object stays in the story; this is its binary/XML relationship graph, not a
//! replacement image or an author-data sidecar.
use std::collections::{BTreeMap, BTreeSet};
use serde::{Deserialize, Serialize};
use base64::{Engine, engine::general_purpose::STANDARD};
use crate::{conditional_format_xml::Element, document_custom_xml as opc};

pub const MAX_PART_BYTES: usize = 16 * 1024 * 1024;
pub const MAX_TOTAL_BYTES: usize = 64 * 1024 * 1024;
pub const MAX_PARTS: usize = 2048;
pub const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
pub const STRICT_REL_NS: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";

/// VML's legacy Office relid has the same owning OPC relationship contract as r:id.
pub fn relationship_attribute(namespace: &str, name: &str) -> bool {
    matches!(namespace, REL_NS | STRICT_REL_NS)
        || namespace == "urn:schemas-microsoft-com:office:office"
            && name.rsplit(':').next() == Some("relid")
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all="camelCase", deny_unknown_fields)]
pub struct Relationship { pub id: String, pub kind: String, pub target: String, pub external: bool }
impl From<opc::CustomXmlRelationship> for Relationship {
    fn from(value: opc::CustomXmlRelationship) -> Self { Self { id: value.id, kind: value.kind, target: value.target, external: value.external } }
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all="camelCase", deny_unknown_fields)]
pub struct Part {
    pub part_name: String, pub content_type: String, pub data_base64: String,
    #[serde(default, skip_serializing_if="Vec::is_empty")] pub relationships: Vec<Relationship>,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all="camelCase", deny_unknown_fields)]
pub struct Package {
    pub version: u32, pub owner_part: String, pub relationships: Vec<Relationship>, pub parts: Vec<Part>,
}
fn invalid(message: &str) -> String { format!("DOCUMENT_DRAWING_PACKAGE_INVALID: {message}") }
pub fn decode(value: &str) -> Result<Vec<u8>, String> {
    if value.len() > MAX_PART_BYTES.div_ceil(3) * 4 { return Err(invalid("native part exceeds byte budget")); }
    let result = STANDARD.decode(value).map_err(|error| invalid(&error.to_string()))?;
    if result.len() > MAX_PART_BYTES { return Err(invalid("native part exceeds byte budget")); } Ok(result)
}
pub fn references(node: &Element) -> BTreeSet<String> {
    fn visit(node: &Element, values: &mut BTreeSet<String>) {
        for (name, value) in &node.attrs {
            if node.attribute_namespaces.get(name).is_some_and(|namespace| relationship_attribute(namespace, name)) { values.insert(value.clone()); }
        }
        for child in &node.children { visit(child, values); }
    }
    let mut values = BTreeSet::new(); visit(node, &mut values); values
}
fn validate_relationships(owner: &str, relationships: &[Relationship]) -> Result<(), String> {
    let mut ids = BTreeSet::new();
    for relationship in relationships {
        if relationship.id.is_empty() || relationship.id.len() > 4096 || relationship.kind.is_empty()
            || relationship.kind.len() > 4096 || relationship.target.is_empty() || relationship.target.len() > 32768
            || !ids.insert(&relationship.id) { return Err(invalid("invalid or duplicate typed relationship")); }
        if !relationship.external { opc::resolve_target(owner, &relationship.target)?; }
    }
    Ok(())
}
impl Package {
    pub fn image_resources(&self) -> Result<Vec<crate::sheet_shape::Resource>, String> {
        let mut resources = Vec::new();
        for relation in &self.relationships {
            let kind = relation.kind.rsplit('/').next().unwrap_or("");
            if !["image", "hyperlink"].contains(&kind) { continue; }
            let (target, mime_type, data_base64) = if relation.external { (Some(relation.target.clone()), None, None) }
                else {
                    let target = opc::resolve_target(&self.owner_part, &relation.target)?;
                    let part = self.parts.iter().find(|part| part.part_name == target).ok_or_else(|| invalid("native image part is missing"))?;
                    (None, Some(part.content_type.clone()), Some(part.data_base64.clone()))
                };
            resources.push(crate::sheet_shape::Resource { id: relation.id.clone(), kind: kind.into(), target, mime_type, data_base64 });
        }
        Ok(resources)
    }
    pub fn validate(&self) -> Result<(), String> {
        if self.version != 1 || self.parts.len() > MAX_PARTS || self.relationships.len() > MAX_PARTS { return Err(invalid("invalid closure version/count")); }
        opc::canonical_part_name(&self.owner_part)?;
        validate_relationships(&self.owner_part, &self.relationships)?;
        let mut names = BTreeSet::new(); let mut bytes = 0usize;
        for part in &self.parts {
            if !names.insert(opc::part_name_key(&part.part_name)?) || !opc::valid_content_type(&part.content_type) { return Err(invalid("invalid or duplicate native part")); }
            if part.data_base64.len() > MAX_PART_BYTES.div_ceil(3) * 4 { return Err(invalid("native part exceeds byte budget")); }
            let data = decode(&part.data_base64)?;
            bytes = bytes.checked_add(data.len()).ok_or_else(|| invalid("native package byte counter overflow"))?;
            if data.len() > MAX_PART_BYTES || bytes > MAX_TOTAL_BYTES { return Err(invalid("native closure exceeds byte budget")); }
            validate_relationships(&part.part_name, &part.relationships)?;
        }
        for (owner, relationships) in std::iter::once((&self.owner_part, &self.relationships)).chain(self.parts.iter().map(|part| (&part.part_name, &part.relationships))) {
            for relationship in relationships.iter().filter(|relationship| !relationship.external) {
                let target = opc::resolve_target(owner, &relationship.target)?;
                if !names.contains(&opc::part_name_key(&target)?) { return Err(invalid("native closure is missing a relationship target")); }
            }
        }
        Ok(())
    }
    pub fn fingerprint(&self) -> Result<String, String> {
        self.validate()?;
        // Bytes of every reachable child (including embedded Office files) take
        // part in the proof. Editing only a chart workbook invalidates it too.
        Ok(crate::sheet_watermark::media_fingerprint(&serde_json::to_vec(self).map_err(|error| invalid(&error.to_string()))?))
    }
}
/// The caller owns ZIP/IO. Each requested part returns its MIME, original bytes
/// and its actual relationships. Cycles are visited once and remain cycles.
pub fn capture(
    owner: &str, drawing: &Element, relationships: &[Relationship],
    load: impl FnMut(&str) -> Result<(String, Vec<u8>, Vec<Relationship>), String>,
) -> Result<Package, String> {
    let used = references(drawing);
    let by_id = relationships.iter().map(|relationship| (relationship.id.as_str(), relationship)).collect::<BTreeMap<_, _>>();
    let roots = used.iter().map(|id| by_id.get(id.as_str()).map(|relationship| (*relationship).clone()).ok_or_else(|| invalid("drawing relationship is missing"))).collect::<Result<Vec<_>, _>>()?;
    capture_relationships(owner, roots, load)
}

/// Retain the complete OPC closure of explicitly selected owner relationships.
/// This also supports owners whose relationship is implicit in their schema.
pub fn capture_relationships(
    owner: &str,
    roots: Vec<Relationship>,
    mut load: impl FnMut(&str) -> Result<(String, Vec<u8>, Vec<Relationship>), String>,
) -> Result<Package, String> {
    validate_relationships(owner, &roots)?;
    let mut pending = roots.iter().filter(|relationship| !relationship.external).map(|relationship| opc::resolve_target(owner, &relationship.target)).collect::<Result<Vec<_>, _>>()?;
    let mut seen = BTreeSet::new(); let mut parts = BTreeMap::new(); let mut total = 0usize;
    while let Some(name) = pending.pop() {
        if !seen.insert(opc::part_name_key(&name)?) { continue; }
        if seen.len() > MAX_PARTS { return Err(invalid("native closure has too many parts")); }
        let (content_type, bytes, relationships) = load(&name)?;
        total = total.checked_add(bytes.len()).ok_or_else(|| invalid("native closure byte counter overflow"))?;
        if bytes.len() > MAX_PART_BYTES || total > MAX_TOTAL_BYTES { return Err(invalid("native closure exceeds byte budget")); }
        validate_relationships(&name, &relationships)?;
        for relationship in relationships.iter().filter(|relationship| !relationship.external) { pending.push(opc::resolve_target(&name, &relationship.target)?); }
        parts.insert(name.clone(), Part { part_name: name, content_type, data_base64: opc::encode_resource(&bytes), relationships });
    }
    let result = Package { version: 1, owner_part: owner.into(), relationships: roots, parts: parts.into_values().collect() };
    result.validate()?; Ok(result)
}
