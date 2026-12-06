//! OPC part and relationship semantics shared by Office signature import/export.
//!
//! Adapted from ONLYOFFICE DesktopEditor/xmlsec/src/src/XmlRels.h and
//! OOXMLSigner.cpp at 17bd0351dd86be42e98382086938e18969a4e7ab. Parts are
//! caller-owned bytes; this layer never opens a file or an external target.

use std::collections::{BTreeMap, BTreeSet};

use crate::conditional_format_xml;
use crate::conditional_format_xml::Element;
use crate::opc_signature_xml;

pub const RELATIONSHIPS_NAMESPACE: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships";
pub const CONTENT_TYPES_NAMESPACE: &str =
    "http://schemas.openxmlformats.org/package/2006/content-types";
pub const SIGNATURE_NAMESPACE: &str =
    "http://schemas.openxmlformats.org/package/2006/digital-signature";
pub const SIGNATURE_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml";
pub const ORIGIN_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-package.digital-signature-origin";
pub const RELATIONSHIPS_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-package.relationships+xml";
pub const ORIGIN_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin";
pub const SIGNATURE_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature";
pub const RELATIONSHIP_TRANSFORM: &str =
    "http://schemas.openxmlformats.org/package/2006/RelationshipTransform";
pub const ORIGIN_PART: &str = "_xmlsignatures/origin.sigs";
pub const ORIGIN_RELATIONSHIPS_PART: &str = "_xmlsignatures/_rels/origin.sigs.rels";
pub const MAXIMUM_SIGNATURES: usize = 32;
pub const MAXIMUM_REFERENCES: usize = 65_536;

/// Validate an actual ZIP part name without collapsing ambiguous dot segments.
pub fn validate_part_name(name: &str) -> Result<(), String> {
    if name.is_empty()
        || name.len() > 4096
        || name.starts_with('/')
        || name.ends_with('/')
        || name.contains(['\\', ':', '?', '#'])
        || name.chars().any(char::is_control)
        || name
            .split('/')
            .any(|segment| segment.is_empty() || matches!(segment, "." | ".."))
    {
        return Err(format!(
            "SIGNATURE_INVALID_PACKAGE: ambiguous part name {name:?}"
        ));
    }
    Ok(())
}

/// Decode a package URI. Escaped separators are rejected rather than allowing
/// a second spelling to choose a different part in the ZIP or content types.
pub fn decode_part_uri(uri: &str) -> Result<String, String> {
    let name = uri.strip_prefix('/').unwrap_or(uri);
    let mut decoded = Vec::with_capacity(name.len());
    let mut cursor = 0;
    let input = name.as_bytes();
    while cursor < input.len() {
        let byte = input[cursor];
        if byte != b'%' {
            decoded.push(byte);
            cursor += 1;
            continue;
        }
        let escape = input
            .get(cursor + 1..cursor + 3)
            .ok_or("SIGNATURE_INVALID_PACKAGE: truncated URI escape")?;
        let digit = |value: u8| match value {
            b'0'..=b'9' => Some(value - b'0'),
            b'a'..=b'f' => Some(value - b'a' + 10),
            b'A'..=b'F' => Some(value - b'A' + 10),
            _ => None,
        };
        let high = digit(escape[0]).ok_or("SIGNATURE_INVALID_PACKAGE: invalid URI escape")?;
        let low = digit(escape[1]).ok_or("SIGNATURE_INVALID_PACKAGE: invalid URI escape")?;
        let value = high * 16 + low;
        if matches!(value, b'/' | b'\\' | b'?' | b'#' | b'%' | b':') {
            return Err("SIGNATURE_INVALID_PACKAGE: URI contains an escaped delimiter".into());
        }
        decoded.push(value);
        cursor += 3;
    }
    let name = String::from_utf8(decoded)
        .map_err(|error| format!("SIGNATURE_INVALID_PACKAGE: {error}"))?;
    validate_part_name(&name)?;
    Ok(name)
}

/// Encode a ZIP name for a Manifest URI; content types remain a literal query.
pub fn encode_part_uri(name: &str) -> Result<String, String> {
    use std::fmt::Write;
    validate_part_name(name)?;
    let mut encoded = String::from("/");
    for byte in name.bytes() {
        if byte.is_ascii_alphanumeric() || matches!(byte, b'-' | b'.' | b'_' | b'~' | b'/') {
            encoded.push(char::from(byte));
        } else {
            let _ = write!(encoded, "%{byte:02X}");
        }
    }
    Ok(encoded)
}

pub fn part_xml<'a>(parts: &'a BTreeMap<String, Vec<u8>>, name: &str) -> Result<&'a str, String> {
    let bytes = parts
        .get(name)
        .ok_or_else(|| format!("SIGNATURE_MISSING_PART: {name}"))?;
    if bytes.len() > opc_signature_xml::SIGNATURE_XML_LIMIT {
        return Err(format!(
            "SIGNATURE_MEMORY_LIMIT: XML part exceeds its budget: {name}"
        ));
    }
    std::str::from_utf8(bytes).map_err(|error| format!("SIGNATURE_INVALID_XML: {name}: {error}"))
}

#[derive(Debug)]
#[non_exhaustive]
pub struct ContentTypes {
    pub root: Element,
    pub defaults: BTreeMap<String, String>,
    pub overrides: BTreeMap<String, String>,
}

impl ContentTypes {
    pub fn parse(source: &str) -> Result<Self, String> {
        let root = conditional_format_xml::parse(source)?;
        if !root.is(CONTENT_TYPES_NAMESPACE, "Types") {
            return Err("SIGNATURE_INVALID_PACKAGE: invalid content-types root".into());
        }
        let mut defaults = BTreeMap::new();
        let mut overrides = BTreeMap::new();
        for node in &root.children {
            let content_type = required_attribute(node, "ContentType")?;
            if content_type.len() > 1024 || content_type.contains(['?', '#']) {
                return Err("SIGNATURE_INVALID_PACKAGE: invalid content type".into());
            }
            if node.is(CONTENT_TYPES_NAMESPACE, "Default") {
                let extension = required_attribute(node, "Extension")?.to_ascii_lowercase();
                if extension.contains(['/', '\\', '.', ':'])
                    || defaults.insert(extension, content_type.into()).is_some()
                {
                    return Err(
                        "SIGNATURE_INVALID_PACKAGE: duplicate or invalid default content type"
                            .into(),
                    );
                }
            } else if node.is(CONTENT_TYPES_NAMESPACE, "Override") {
                let uri = required_attribute(node, "PartName")?;
                if !uri.starts_with('/') {
                    return Err(
                        "SIGNATURE_INVALID_PACKAGE: content-type override is not absolute".into(),
                    );
                }
                if overrides
                    .insert(decode_part_uri(uri)?, content_type.into())
                    .is_some()
                {
                    return Err("SIGNATURE_INVALID_PACKAGE: duplicate content-type override".into());
                }
            } else {
                return Err("SIGNATURE_INVALID_PACKAGE: unsupported content-types child".into());
            }
        }
        Ok(Self {
            root,
            defaults,
            overrides,
        })
    }

    pub fn for_part(&self, name: &str) -> Result<&str, String> {
        if let Some(value) = self.overrides.get(name) {
            return Ok(value);
        }
        let extension = name
            .rsplit('/')
            .next()
            .unwrap_or(name)
            .rsplit_once('.')
            .map(|(_, extension)| extension.to_ascii_lowercase());
        extension
            .and_then(|extension| self.defaults.get(&extension))
            .map(String::as_str)
            .ok_or_else(|| format!("SIGNATURE_INVALID_PACKAGE: untyped part {name}"))
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub struct Relationship {
    pub id: String,
    pub kind: String,
    pub target: String,
    pub external: bool,
}

pub fn required_attribute<'a>(node: &'a Element, name: &str) -> Result<&'a str, String> {
    node.attribute_ns("", name)
        .filter(|value| !value.is_empty())
        .ok_or_else(|| format!("SIGNATURE_INVALID_XML: {} lacks {name}", node.name))
}

/// Relationships are normalized by their expanded names and unique Id.
pub fn relationships(source: &str) -> Result<Vec<Relationship>, String> {
    let root = conditional_format_xml::parse(source)?;
    if !root.is(RELATIONSHIPS_NAMESPACE, "Relationships") {
        return Err("SIGNATURE_INVALID_PACKAGE: invalid relationships root".into());
    }
    let mut result = Vec::new();
    let mut ids = BTreeSet::new();
    for node in &root.children {
        if !node.is(RELATIONSHIPS_NAMESPACE, "Relationship") {
            return Err("SIGNATURE_INVALID_PACKAGE: invalid relationship child".into());
        }
        let id = required_attribute(node, "Id")?;
        if id.len() > 1024 || !ids.insert(id.to_string()) {
            return Err("SIGNATURE_INVALID_PACKAGE: duplicate or oversized relationship Id".into());
        }
        let external = match node.attribute_ns("", "TargetMode").unwrap_or("Internal") {
            "Internal" => false,
            "External" => true,
            _ => return Err("SIGNATURE_INVALID_PACKAGE: invalid TargetMode".into()),
        };
        result.push(Relationship {
            id: id.into(),
            kind: required_attribute(node, "Type")?.into(),
            target: required_attribute(node, "Target")?.into(),
            external,
        });
        if result.len() > MAXIMUM_REFERENCES {
            return Err("SIGNATURE_MEMORY_LIMIT: relationship count exceeds its budget".into());
        }
    }
    Ok(result)
}

pub fn relationships_part(source: &str) -> Result<String, String> {
    if source.is_empty() {
        return Ok("_rels/.rels".into());
    }
    validate_part_name(source)?;
    Ok(match source.rsplit_once('/') {
        Some((directory, file)) => format!("{directory}/_rels/{file}.rels"),
        None => format!("_rels/{source}.rels"),
    })
}

pub fn relationship_source(part: &str) -> Result<String, String> {
    if part == "_rels/.rels" {
        return Ok(String::new());
    }
    let (directory, file) = if let Some(file) = part.strip_prefix("_rels/") {
        ("", file)
    } else {
        part.rsplit_once("/_rels/")
            .ok_or("SIGNATURE_INVALID_PACKAGE: invalid relationship part path")?
    };
    let file = file
        .strip_suffix(".rels")
        .ok_or("SIGNATURE_INVALID_PACKAGE: invalid relationship part suffix")?;
    let result = if directory.is_empty() {
        file.into()
    } else {
        format!("{directory}/{file}")
    };
    validate_part_name(&result)?;
    Ok(result)
}

/// Resolve relative OPC relationship targets while forbidding escape above
/// the package root. This never treats a target as an OS filesystem path.
pub fn resolve_relationship_target(source: &str, target: &str) -> Result<String, String> {
    let target = target.split('#').next().unwrap_or(target);
    if target.contains(['\\', '?', ':']) {
        return Err("SIGNATURE_INVALID_PACKAGE: invalid internal relationship target".into());
    }
    let mut segments = if target.starts_with('/') {
        Vec::new()
    } else {
        source
            .rsplit_once('/')
            .map(|(directory, _)| directory.split('/').collect())
            .unwrap_or_default()
    };
    for segment in target.trim_start_matches('/').split('/') {
        match segment {
            "." => {}
            ".." => {
                if segments.pop().is_none() {
                    return Err(
                        "SIGNATURE_INVALID_PACKAGE: relationship escapes package root".into(),
                    );
                }
            }
            "" => {
                return Err("SIGNATURE_INVALID_PACKAGE: empty relationship target segment".into());
            }
            value => segments.push(value),
        }
    }
    decode_part_uri(&segments.join("/"))
}

/// Exclusions follow OPC content semantics rather than directory names. An
/// ordinary author part placed in docProps/ or _xmlsignatures/ remains covered.
pub fn excluded_from_content_signature(name: &str, content: &ContentTypes) -> Result<bool, String> {
    if name == "[Content_Types].xml" {
        return Ok(true);
    }
    let kind = content.for_part(name)?;
    Ok(matches!(
        kind,
        SIGNATURE_CONTENT_TYPE
            | ORIGIN_CONTENT_TYPE
            | "application/vnd.openxmlformats-package.core-properties+xml"
            | "application/vnd.openxmlformats-officedocument.extended-properties+xml"
            | "application/vnd.openxmlformats-officedocument.custom-properties+xml"
    ))
}

pub fn relationship_needs_signature(relationship: &Relationship) -> bool {
    !matches!(
        relationship.kind.as_str(),
        ORIGIN_RELATIONSHIP
            | SIGNATURE_RELATIONSHIP
            | "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
            | "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties"
            | "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"
            | "http://purl.oclc.org/ooxml/officeDocument/relationships/extendedProperties"
            | "http://purl.oclc.org/ooxml/officeDocument/relationships/customProperties"
    )
}

/// Apply OPC RelationshipTransform: select Id/type, sort by Id, and emit
/// explicit TargetMode. Other attributes/formatting do not enter this node set.
pub fn relationship_transform(
    source: &str,
    selected_ids: &BTreeSet<String>,
    selected_types: &BTreeSet<String>,
    canonicalization: &str,
    maximum: usize,
) -> Result<(Vec<u8>, BTreeSet<String>), String> {
    let mut entries = relationships(source)?;
    entries
        .retain(|entry| selected_ids.contains(&entry.id) || selected_types.contains(&entry.kind));
    let found: BTreeSet<String> = entries.iter().map(|entry| entry.id.clone()).collect();
    if !selected_ids.is_subset(&found) {
        return Err("SIGNATURE_MISSING_RELATIONSHIP: a selected SourceId no longer exists".into());
    }
    entries.sort_by(|left, right| left.id.cmp(&right.id));
    let mut root = Element::new(RELATIONSHIPS_NAMESPACE, "Relationships");
    root.set_attr("xmlns", RELATIONSHIPS_NAMESPACE);
    for entry in entries {
        let mut node = Element::new(RELATIONSHIPS_NAMESPACE, "Relationship");
        node.set_attr("Id", entry.id);
        node.set_attr("Type", entry.kind);
        node.set_attr("Target", entry.target);
        node.set_attr(
            "TargetMode",
            if entry.external {
                "External"
            } else {
                "Internal"
            },
        );
        root.push(node);
    }
    Ok((
        opc_signature_xml::canonicalize_element(
            &root,
            &Default::default(),
            canonicalization,
            &BTreeSet::new(),
            maximum,
        )?,
        found,
    ))
}

/// Discover signatures from the OPC origin graph, also returning orphan typed
/// signature parts so malformed packages cannot conceal existing signatures.
pub fn signature_parts(
    parts: &BTreeMap<String, Vec<u8>>,
    content: &ContentTypes,
) -> Result<(Vec<String>, Vec<String>), String> {
    let mut found = BTreeSet::new();
    let mut linked_origins = BTreeSet::new();
    let mut problems = Vec::new();
    let origins = if parts.contains_key("_rels/.rels") {
        relationships(part_xml(parts, "_rels/.rels")?)?
            .into_iter()
            .filter(|entry| entry.kind == ORIGIN_RELATIONSHIP)
            .collect::<Vec<_>>()
    } else {
        Vec::new()
    };
    if origins.len() > 1 {
        problems.push("duplicate signature origin relationships".into());
    }
    for origin in origins {
        if origin.external {
            problems.push("external signature origin".into());
            continue;
        }
        let name = match resolve_relationship_target("", &origin.target) {
            Ok(name) => name,
            Err(error) => {
                problems.push(error);
                continue;
            }
        };
        if !parts.contains_key(&name) || content.for_part(&name)? != ORIGIN_CONTENT_TYPE {
            problems.push(format!("invalid signature origin {name}"));
            continue;
        }
        linked_origins.insert(name.clone());
        let rels = relationships_part(&name)?;
        if !parts.contains_key(&rels) {
            problems.push(format!("signature origin lacks relationships {name}"));
            continue;
        }
        let entries = match part_xml(parts, &rels).and_then(relationships) {
            Ok(entries) => entries,
            Err(error) => {
                problems.push(error);
                continue;
            }
        };
        if !entries
            .iter()
            .any(|entry| entry.kind == SIGNATURE_RELATIONSHIP)
        {
            problems.push(format!("signature origin has no signatures {name}"));
        }
        for entry in entries {
            if entry.kind != SIGNATURE_RELATIONSHIP {
                continue;
            }
            if entry.external {
                problems.push("external signature part".into());
                continue;
            }
            let target = match resolve_relationship_target(&name, &entry.target) {
                Ok(target) => target,
                Err(error) => {
                    problems.push(error);
                    continue;
                }
            };
            if !parts.contains_key(&target) || content.for_part(&target)? != SIGNATURE_CONTENT_TYPE
            {
                problems.push(format!("invalid signature target {target}"));
            } else if !found.insert(target) {
                problems.push("duplicate signature part relationship".into());
            }
        }
    }
    for name in parts.keys() {
        if name == "[Content_Types].xml" {
            continue;
        }
        let kind = content.for_part(name)?;
        if kind == ORIGIN_CONTENT_TYPE && !linked_origins.contains(name) {
            problems.push(format!("orphan signature origin {name}"));
        }
        if kind == SIGNATURE_CONTENT_TYPE && !found.contains(name) {
            problems.push(format!("orphan signature part {name}"));
            found.insert(name.clone());
        }
    }
    if found.len() > MAXIMUM_SIGNATURES {
        return Err("SIGNATURE_MEMORY_LIMIT: signature count exceeds its budget".into());
    }
    Ok((found.into_iter().collect(), problems))
}
