//! Bounded OPC dependency closure for actual Word drawings. The editable native
//! object stays in the story; this is its binary/XML relationship graph, not a
//! replacement image or an author-data sidecar.
use std::collections::{BTreeMap, BTreeSet};
use std::io::{self, Write};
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
/// Check Word object and preview references in their original story before
/// extracting the payload or rebinding IDs for a new destination story.
/// Link-only field codes can legitimately omit the relationship.
pub fn word_object_relationship<'a, 'b>(
    root: &Element,
    ole: &'a Element,
    links: impl Iterator<Item = (&'b str, &'b str)>,
) -> Result<Option<&'a str>, String> {
    let mut kinds = BTreeMap::new();
    for (id, kind) in links {
        if kinds.insert(id, kind).is_some() {
            return Err("OFFICE_NATIVE_EMBED_INVALID: duplicate story relationship".into());
        }
    }
    fn validate(node: &Element, kinds: &BTreeMap<&str, &str>) -> Result<(), String> {
        let image = node.is("urn:schemas-microsoft-com:vml", "imagedata");
        for (name, id) in &node.attrs {
            let Some(namespace) = node.attribute_namespaces.get(name) else {
                continue;
            };
            if !relationship_attribute(namespace, name) {
                continue;
            }
            let kind = kinds
                .get(id.as_str())
                .ok_or("OFFICE_NATIVE_EMBED_INVALID: missing story relationship")?;
            if image
                && matches!(name.rsplit(':').next(), Some("id" | "relid"))
                && !opc::relationship_is(kind, "image")
            {
                return Err(
                    "OFFICE_NATIVE_EMBED_INVALID: invalid Word preview relationship".into(),
                );
            }
        }
        for child in &node.children {
            validate(child, kinds)?;
        }
        Ok(())
    }
    validate(root, &kinds)?;
    let id = match (
        ole.attribute_ns(REL_NS, "id"),
        ole.attribute_ns(STRICT_REL_NS, "id"),
    ) {
        (None, None) if ole.attribute_ns("", "Type") == Some("Link") => return Ok(None),
        (Some(id), None) | (None, Some(id)) => id,
        _ => return Err("OFFICE_NATIVE_EMBED_INVALID: expected one OLE relationship".into()),
    };
    let kind = kinds
        .get(id)
        .ok_or("OFFICE_NATIVE_EMBED_INVALID: missing OLE relationship")?;
    if !opc::relationship_is(kind, "oleObject") && !opc::relationship_is(kind, "package") {
        return Err(
            "OFFICE_NATIVE_EMBED_INVALID: OLE object addresses a non-object relationship".into(),
        );
    }
    Ok(Some(id))
}

impl Package {

    /// Resolve local aliases with the OPC key used when capturing the closure.
    /// Relationship IDs and external URLs keep their original spelling.
    pub fn image_resources(&self) -> Result<Vec<crate::sheet_shape::Resource>, String> {
        let mut parts = BTreeMap::new();
        for part in &self.parts {
            let key = opc::part_name_key(&part.part_name)?;
            if parts.insert(key, part).is_some() {
                return Err(invalid("duplicate native image part"));
            }
        }
        let mut resources = Vec::new();
        for relation in &self.relationships {
            let kind = relation.kind.rsplit('/').next().unwrap_or("");
            if !["image", "hyperlink"].contains(&kind) {
                continue;
            }
            let (target, mime_type, data_base64) = if relation.external {
                (Some(relation.target.clone()), None, None)
            } else {
                let target = opc::resolve_target(&self.owner_part, &relation.target)?;
                let part = parts
                    .get(&opc::part_name_key(&target)?)
                    .ok_or_else(|| invalid("native image part is missing"))?;
                (
                    None,
                    Some(part.content_type.clone()),
                    Some(part.data_base64.clone()),
                )
            };
            resources.push(crate::sheet_shape::Resource {
                id: relation.id.clone(),
                kind: kind.into(),
                target,
                mime_type,
                data_base64,
            });
        }
        Ok(resources)
    }
    pub fn validate(&self) -> Result<(), String> {
        for part in self.decoded_parts()? {
            part?;
        }
        Ok(())
    }

    /// Check the full relationship graph before decoding parts. Each yielded
    /// buffer has been charged to the package byte limit and can be moved to
    /// the output package. Consumers must propagate iterator errors.
    pub fn decoded_parts(
        &self,
    ) -> Result<impl Iterator<Item = Result<(&Part, Vec<u8>), String>> + '_, String> {
        self.validate_graph()?;
        let mut total_bytes = 0usize;
        Ok(self.parts.iter().map(move |part| {
            // For canonical Base64, the decoded size is exact once padding
            // is accounted for. The decoder still validates the full input.
            let encoded = part.data_base64.as_bytes();
            let padding = match encoded {
                [.., b'=', b'='] => 2,
                [.., b'='] => 1,
                _ => 0,
            };
            let decoded_bytes = (encoded.len() / 4 * 3).saturating_sub(padding);
            if decoded_bytes > MAX_PART_BYTES || decoded_bytes > MAX_TOTAL_BYTES - total_bytes {
                return Err(invalid("native closure exceeds byte budget"));
            }
            let data = decode(&part.data_base64)?;
            let next_total = total_bytes
                .checked_add(data.len())
                .ok_or_else(|| invalid("native package byte counter overflow"))?;
            if next_total > MAX_TOTAL_BYTES {
                return Err(invalid("native closure exceeds byte budget"));
            }
            total_bytes = next_total;
            Ok((part, data))
        }))
    }

    fn validate_graph(&self) -> Result<(), String> {
        if self.version != 1 || self.parts.len() > MAX_PARTS || self.relationships.len() > MAX_PARTS {
            return Err(invalid("invalid closure version/count"));
        }
        opc::canonical_part_name(&self.owner_part)?;
        validate_relationships(&self.owner_part, &self.relationships)?;
        let mut names = BTreeSet::new();
        for part in &self.parts {
            if !names.insert(opc::part_name_key(&part.part_name)?)
                || !opc::valid_content_type(&part.content_type)
            {
                return Err(invalid("invalid or duplicate native part"));
            }
            if part.data_base64.len() > MAX_PART_BYTES.div_ceil(3) * 4 {
                return Err(invalid("native part exceeds byte budget"));
            }
            validate_relationships(&part.part_name, &part.relationships)?;
        }
        let owners = std::iter::once((&self.owner_part, &self.relationships))
            .chain(self.parts.iter().map(|part| (&part.part_name, &part.relationships)));
        for (owner, relationships) in owners {
            for relationship in relationships.iter().filter(|relationship| !relationship.external) {
                let target = opc::resolve_target(owner, &relationship.target)?;
                if !names.contains(&opc::part_name_key(&target)?) {
                    return Err(invalid("native closure is missing a relationship target"));
                }
            }
        }
        Ok(())
    }
    pub fn fingerprint(&self) -> Result<String, String> {
        self.validate()?;
        // Bytes of every reachable child (including embedded Office files) take
        // part in the proof. Stream the same compact JSON bytes and FNV-1a
        // state as the original fingerprint without retaining a second package.
        let mut fingerprint = PackageFingerprint(0xcbf29ce484222325);
        serde_json::to_writer(&mut fingerprint, self).map_err(|error| invalid(&error.to_string()))?;
        Ok(format!("{:016x}", fingerprint.0))
    }
}

struct PackageFingerprint(u64);

impl Write for PackageFingerprint {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        for byte in bytes {
            self.0 ^= u64::from(*byte);
            self.0 = self.0.wrapping_mul(0x100000001b3);
        }
        Ok(bytes.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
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
    // The raw lengths were charged before encoding, and this module produced
    // every Base64 string. Verify the assembled graph without decoding it back.
    result.validate_graph()?;
    Ok(result)
}

#[cfg(test)]
mod tests {
    use super::{Package, Relationship};
    use crate::document_drawing_package as drawing;
    use crate::sheet_watermark;

    fn fixture() -> Package {
        let relation = |id: &str, target: &str| Relationship {
            id: id.into(),
            kind: "urn:fixture:resource".into(),
            target: target.into(),
            external: false,
        };
        drawing::capture_relationships(
            "word/document.xml",
            vec![relation("rId1", "media/image.bin")],
            |name| match name {
                "word/media/image.bin" => Ok((
                    "application/octet-stream".into(),
                    vec![0x80, 0, 0xff, 0x80],
                    vec![relation("rIdChild", "opaque.bin")],
                )),
                "word/media/opaque.bin" => Ok((
                    "application/octet-stream".into(),
                    vec![0x7f, 0x01],
                    vec![relation("rIdCycle", "image.bin")],
                )),
                _ => Err(format!("Unexpected fixture part {name}")),
            },
        )
        .expect("cyclic native part graph with two binary resources")
    }

    #[test]
    fn image_aliases_share_one_part_and_keep_independent_references() {
        let relation = |id: &str, target: &str, external: bool| Relationship {
            id: id.into(),
            kind: format!("{}/image", drawing::REL_NS),
            target: target.into(),
            external,
        };
        let url = "https://example.org/Preview.PNG";
        let mut package = drawing::capture_relationships(
            "word/header1.xml",
            vec![
                relation("a", "MEDIA/PREVIEW.PNG", false),
                relation("b", "media/preview.png", false),
                relation("c", url, true),
            ],
            |_| Ok(("image/png".into(), vec![1, 2], Vec::new())),
        )
        .expect("two internal spellings resolve to one native image");
        assert_eq!(
            package.parts.len(),
            1,
            "capture keeps a single physical part"
        );
        let resources = package
            .image_resources()
            .expect("both aliases must resolve");
        assert_eq!(resources.len(), 3, "keep each relationship in source order");
        assert_eq!(resources[0].id, "a", "uppercase target keeps its own id");
        assert_eq!(resources[1].id, "b", "lowercase target keeps its own id");
        for resource in &resources[..2] {
            assert_eq!(
                resource.data_base64.as_deref(),
                Some("AQI="),
                "aliases must point to the captured bytes"
            );
        }
        assert_eq!(
            resources[2].target.as_deref(),
            Some(url),
            "keep external URL"
        );
        let mut duplicate = package.parts[0].clone();
        duplicate.part_name = "word/MEDIA/Preview.PNG".into();
        package.parts.push(duplicate);
        assert!(
            package.image_resources().is_err(),
            "two actual parts with the same canonical key are ambiguous"
        );
    }

    #[test]
    fn decoded_parts_preserve_source_bytes_and_validate_relationships_first() {
        let mut package = fixture();
        let decoded = package
            .decoded_parts()
            .expect("known complete relationship graph")
            .collect::<Result<Vec<_>, _>>()
            .expect("valid source data");
        assert_eq!(decoded[0].1, [0x80, 0, 0xff, 0x80]);
        assert_eq!(decoded[1].1, [0x7f, 0x01]);
        assert_eq!(decoded[1].0.relationships[0].target, "image.bin");

        package.parts[0].data_base64 = "bad!".into();
        assert!(
            package.validate().is_err(),
            "valid relationships must not allow invalid binary data",
        );
        package.parts[1].relationships[0].target = "absent.bin".into();
        let Err(error) = package.decoded_parts() else {
            panic!("the complete dependency graph must be checked before yielding bytes");
        };
        assert!(
            error.contains("missing a relationship target"),
            "report the invalid dependency graph before decoding the resources",
        );
    }

    #[test]
    fn streaming_fingerprint_matches_saved_compact_json_fingerprints() {
        let package = fixture();
        let original = serde_json::to_vec(&package).expect("original compact JSON");
        assert_eq!(
            package.fingerprint().expect("streamed fingerprint"),
            sheet_watermark::media_fingerprint(&original),
        );
    }
}
