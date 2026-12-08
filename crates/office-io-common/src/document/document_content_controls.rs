//! Native SDT addresses and authored-property freshness shared by DOCX IO.
//! Text and row positions are always read from the current native structure;
//! a sidecar can retain identity and non-native properties, never old content.
use std::collections::BTreeSet;

use serde::{Deserialize, Serialize};
use serde_json::{Value, json};

use crate::chart_xml::Node;

pub const WORD_NAMESPACE: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
pub const STRICT_WORD_NAMESPACE: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
pub const WORD_2010_NAMESPACE: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
pub const WORD_2012_NAMESPACE: &str = "http://schemas.microsoft.com/office/word/2012/wordml";
pub const CONTROL_SOURCE_NAMESPACE: &str = "urn:office-studio:content-controls:1";
pub const CONTROL_SOURCE_PART: &str = "customXml/office-content-controls.xml";
pub const CONTROL_SOURCE_TARGET: &str = "../customXml/office-content-controls.xml";
pub const MAX_CONTROL_COUNT: usize = 100_000;
pub const MAX_CONTROL_SOURCE_BYTES: usize = 16 * 1024 * 1024;

pub fn word(node: &Node, name: &str) -> bool {
    node.name == name
        && matches!(
            node.namespace.as_deref(),
            Some(WORD_NAMESPACE | STRICT_WORD_NAMESPACE)
        )
}

pub fn word_attribute<'a>(node: &'a Node, name: &str) -> Option<&'a str> {
    node.attribute_ns(WORD_NAMESPACE, name)
        .or_else(|| node.attribute_ns(STRICT_WORD_NAMESPACE, name))
}

/// These SDTs are already owned by the formula/code/story-lock adapters. Their
/// marker must survive extraction and must not create an additional user control.
pub fn internal_feature_tag(tag: &str) -> bool {
    tag.starts_with("office-latex:v1:")
        || tag.starts_with("office-code:v1:")
        || tag.starts_with("office_story_lock_v1_")
}

/// Only native content wrappers are transparent. A descendant table cannot
/// contribute its rows/cells to the outer table's topology.
pub fn word_children<'a>(root: &'a Node, name: &str) -> Vec<&'a Node> {
    fn visit<'a>(root: &'a Node, name: &str, output: &mut Vec<&'a Node>) {
        for node in &root.children {
            if word(node, name) {
                output.push(node);
            } else if word(node, "sdt") {
                if let Some(content) = node.children.iter().find(|node| word(node, "sdtContent")) {
                    visit(content, name, output);
                }
            } else if ["sdtContent", "customXml", "ins", "moveTo"]
                .iter()
                .any(|tag| word(node, tag))
            {
                visit(node, name, output);
            }
        }
    }
    let mut output = Vec::new();
    visit(root, name, &mut output);
    output
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct NativeControlTextRange {
    pub block_id: String,
    pub start_offset: usize,
    pub end_offset: usize,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub start_note_reference_count: Option<usize>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub end_note_reference_count: Option<usize>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct NativeControlRowRange {
    pub table_block_id: String,
    pub row_indexes: Vec<usize>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct NativeDocumentContentControl {
    pub id: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub parent_id: Option<String>,
    pub properties: Value,
    pub text_ranges: Vec<NativeControlTextRange>,
    #[serde(default, skip_serializing_if = "is_false")]
    pub has_object_content: bool,
    #[serde(default, skip_serializing_if = "is_zero")]
    pub object_content_count: usize,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub block_ids: Vec<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub table_row_range: Option<NativeControlRowRange>,
    pub part_name: String,
    pub story: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub note_id: Option<i64>,
    pub source_xml: String,
}

fn is_false(value: &bool) -> bool {
    !*value
}
fn is_zero(value: &usize) -> bool {
    *value == 0
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ControlSourceEntry {
    pub native_id: String,
    pub id: String,
    pub properties_signature: String,
    pub properties: Value,
}

fn canonical_namespace(namespace: Option<&str>) -> &str {
    match namespace {
        Some(STRICT_WORD_NAMESPACE) => WORD_NAMESPACE,
        Some(value) => value,
        None => "",
    }
}

fn signature_node(node: &Node) -> Value {
    let mut attributes = node
        .expanded_attrs
        .iter()
        .flat_map(|(namespace, attributes)| {
            attributes.iter().map(move |(name, value)| {
                (
                    canonical_namespace(Some(namespace)),
                    name.as_str(),
                    value.as_str(),
                )
            })
        })
        .collect::<Vec<_>>();
    attributes.sort_unstable();
    json!([
        canonical_namespace(node.namespace.as_deref()),
        node.name,
        attributes,
        node.text.trim(),
        node.children.iter().map(signature_node).collect::<Vec<_>>()
    ])
}

pub fn properties_signature(
    properties: Option<&Node>,
    end_properties: Option<&Node>,
) -> Result<String, String> {
    signature_hash(&json!([
        properties.map(signature_node),
        end_properties.map(signature_node)
    ]))
}

fn signature_hash(value: &Value) -> Result<String, String> {
    let data = serde_json::to_vec(value).map_err(|error| error.to_string())?;
    let mut hash = 0xcbf29ce484222325u64;
    for byte in data {
        hash ^= u64::from(byte);
        hash = hash.wrapping_mul(0x100000001b3);
    }
    Ok(format!("{hash:016x}"))
}

fn property_kind(node: &Node) -> Option<bool> {
    let namespace = canonical_namespace(node.namespace.as_deref());
    let kind = match namespace {
        WORD_NAMESPACE => match node.name.as_str() {
            "id" | "alias" | "tag" | "lock" | "dataBinding" | "rPr" | "label" | "tabIndex"
            | "appearance" | "color" | "temporary" | "showingPlcHdr" | "placeholder" => false,
            "text" | "richText" | "date" | "dropDownList" | "comboBox" | "picture" | "group"
            | "docPartObj" | "docPartList" | "bibliography" | "citation" | "equation" => true,
            _ => return None,
        },
        WORD_2010_NAMESPACE if node.name == "checkbox" => true,
        WORD_2012_NAMESPACE => match node.name.as_str() {
            "appearance" | "color" | "dataBinding" => false,
            "repeatingSection" | "repeatingSectionItem" => true,
            _ => return None,
        },
        _ => return None,
    };
    Some(kind)
}

/// Hash native SDT property semantics while retaining all values and nested order.
///
/// ONLYOFFICE `OOXML/DocxFormat/Logic/Sdt.cpp` at 17bd0351 reads singleton
/// properties by name. Word SaveAs2 reorders those properties and adds an empty
/// sdtEndPr. Neither operation changes the control. Unknown/duplicate properties
/// and conflicting control kinds remain order-sensitive; list items and run
/// properties are never sorted. Readers also accept the original exact signature
/// so unchanged previously exported documents retain their authored properties.
pub fn normalized_properties_signature(
    properties: Option<&Node>,
    end_properties: Option<&Node>,
) -> Result<String, String> {
    let properties = properties.map(|node| {
        let mut value = signature_node(node);
        let mut seen = BTreeSet::new();
        let mut kinds = 0;
        let sortable = word(node, "sdtPr")
            && node.children.iter().all(|child| {
                let Some(kind) = property_kind(child) else {
                    return false;
                };
                kinds += usize::from(kind);
                kinds <= 1
                    && seen.insert((
                        canonical_namespace(child.namespace.as_deref()),
                        child.name.as_str(),
                    ))
            });
        if sortable {
            let mut children = node.children.iter().collect::<Vec<_>>();
            children.sort_by_key(|child| {
                (
                    canonical_namespace(child.namespace.as_deref()),
                    child.name.as_str(),
                )
            });
            value[4] = Value::Array(children.into_iter().map(signature_node).collect());
        }
        value
    });
    let end_properties = end_properties.filter(|node| {
        !word(node, "sdtEndPr")
            || !node.expanded_attrs.is_empty()
            || !node.children.is_empty()
            || !node.text.trim().is_empty()
    });
    signature_hash(&json!([properties, end_properties.map(signature_node)]))
}

pub fn validate_source_entries(entries: &[ControlSourceEntry]) -> Result<(), String> {
    if entries.len() > MAX_CONTROL_COUNT {
        return Err("DOCX_SDT_RESOURCE_LIMIT: too many authored content controls".into());
    }
    let mut ids = BTreeSet::new();
    let mut native_ids = BTreeSet::new();
    let mut bytes = 0usize;
    for entry in entries {
        if entry.id.trim().is_empty()
            || entry.id.len() > 4096
            || !ids.insert(entry.id.as_str())
            || entry
                .native_id
                .parse::<u32>()
                .ok()
                .filter(|id| *id > 0)
                .is_none()
            || !native_ids.insert(entry.native_id.as_str())
            || entry.properties_signature.len() != 16
            || !entry
                .properties_signature
                .bytes()
                .all(|byte| byte.is_ascii_hexdigit())
            || !entry.properties.is_object()
        {
            return Err(
                "DOCX content-control source has invalid or duplicate identity/properties".into(),
            );
        }
        bytes = bytes
            .checked_add(
                serde_json::to_vec(entry)
                    .map_err(|error| error.to_string())?
                    .len(),
            )
            .filter(|bytes| *bytes <= MAX_CONTROL_SOURCE_BYTES)
            .ok_or("DOCX_SDT_RESOURCE_LIMIT: authored control properties exceed 16 MiB")?;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn row_wrappers_are_transparent_but_nested_tables_and_extension_names_are_not() {
        let xml = format!(
            "<w:tbl xmlns:w=\"{WORD_NAMESPACE}\" xmlns:x=\"urn:other\"><w:sdt><w:sdtPr><x:tr/></w:sdtPr><w:sdtContent><w:sdt><w:sdtContent><w:tr><w:tc><w:tbl><w:tr/></w:tbl></w:tc></w:tr></w:sdtContent></w:sdt></w:sdtContent></w:sdt><x:tr/><w:tr/></w:tbl>"
        );
        let root = crate::chart_xml::parse(&xml).unwrap();
        assert_eq!(word_children(&root, "tr").len(), 2);
        assert_eq!(word_children(word_children(&root, "tr")[0], "tc").len(), 1);
    }

    #[test]
    fn native_property_freshness_ignores_prefixes_and_retains_unknown_namespaces() {
        let first = crate::chart_xml::parse(&format!("<w:sdtPr xmlns:w=\"{WORD_NAMESPACE}\"><w:id w:val=\"1\"/><w:tag w:val=\"x\"/></w:sdtPr>")).unwrap();
        let second = crate::chart_xml::parse(&format!("<q:sdtPr xmlns:q=\"{STRICT_WORD_NAMESPACE}\"><q:id q:val=\"1\"/><q:tag q:val=\"x\"/></q:sdtPr>")).unwrap();
        assert_eq!(
            properties_signature(Some(&first), None).unwrap(),
            properties_signature(Some(&second), None).unwrap()
        );
        let changed = crate::chart_xml::parse(&format!("<w:sdtPr xmlns:w=\"{WORD_NAMESPACE}\" xmlns:x=\"urn:other\"><w:id w:val=\"1\"/><x:tag x:val=\"x\"/></w:sdtPr>")).unwrap();
        assert_ne!(
            properties_signature(Some(&first), None).unwrap(),
            properties_signature(Some(&changed), None).unwrap()
        );
    }

    #[test]
    fn normalized_control_properties_accept_word_order_and_empty_end_properties() {
        let original = crate::chart_xml::parse(&format!("<w:sdtPr xmlns:w=\"{WORD_NAMESPACE}\"><w:id w:val=\"1\"/><w:tag w:val=\"office-structure:v1:columns\"/></w:sdtPr>")).expect("original properties");
        let current = crate::chart_xml::parse(&format!("<q:sdtPr xmlns:q=\"{STRICT_WORD_NAMESPACE}\"><q:tag q:val=\"office-structure:v1:columns\"/><q:id q:val=\"1\"/></q:sdtPr>")).expect("Word reordered properties");
        let empty_end =
            crate::chart_xml::parse(&format!("<w:sdtEndPr xmlns:w=\"{WORD_NAMESPACE}\"/>"))
                .expect("empty Word end properties");
        assert_eq!(
            properties_signature(Some(&original), None).expect("legacy signature"),
            normalized_properties_signature(Some(&current), Some(&empty_end))
                .expect("normalized signature"),
            "the existing id/tag source remains valid after Word's harmless rewrite"
        );
    }

    #[test]
    fn normalized_control_properties_retain_author_values_and_nested_list_order() {
        let xml = format!(
            "<w:sdtPr xmlns:w=\"{WORD_NAMESPACE}\"><w:id w:val=\"1\"/><w:tag w:val=\"author\"/><w:dropDownList><w:listItem w:value=\"a\"/><w:listItem w:value=\"b\"/></w:dropDownList></w:sdtPr>"
        );
        let original = crate::chart_xml::parse(&xml).expect("dropdown properties");
        let signature =
            normalized_properties_signature(Some(&original), None).expect("original signature");
        for changed in [
            xml.replace("w:val=\"author\"", "w:val=\"edited\""),
            xml.replace(
                "<w:listItem w:value=\"a\"/><w:listItem w:value=\"b\"/>",
                "<w:listItem w:value=\"b\"/><w:listItem w:value=\"a\"/>",
            ),
            xml.replace(
                "</w:sdtPr>",
                "<w:lock w:val=\"sdtContentLocked\"/></w:sdtPr>",
            ),
        ] {
            let current = crate::chart_xml::parse(&changed).expect("changed native properties");
            assert_ne!(
                signature,
                normalized_properties_signature(Some(&current), None).expect("current signature"),
                "author tags, dropdown order and content locks must invalidate stale properties"
            );
        }
        let end = crate::chart_xml::parse(&format!(
            "<w:sdtEndPr xmlns:w=\"{WORD_NAMESPACE}\"><w:rPr><w:b/></w:rPr></w:sdtEndPr>"
        ))
        .expect("formatted end properties");
        assert_ne!(
            signature,
            normalized_properties_signature(Some(&original), Some(&end))
                .expect("formatted end signature"),
            "actual end formatting cannot be treated as an empty default"
        );
    }

    #[test]
    fn ambiguous_and_unknown_property_order_remains_part_of_the_signature() {
        for (first, second) in [
            ("<w:tag w:val=\"first\"/>", "<w:tag w:val=\"second\"/>"),
            ("<w:text/>", "<w:picture/>"),
            ("<x:custom/>", "<w:id w:val=\"1\"/>"),
        ] {
            let parse = |body: String| {
                crate::chart_xml::parse(&format!(
                    "<w:sdtPr xmlns:w=\"{WORD_NAMESPACE}\" xmlns:x=\"urn:author\">{body}</w:sdtPr>"
                ))
                .expect("native properties")
            };
            let original = parse(format!("{first}{second}"));
            let changed = parse(format!("{second}{first}"));
            assert_ne!(
                normalized_properties_signature(Some(&original), None).expect("original signature"),
                normalized_properties_signature(Some(&changed), None).expect("changed signature"),
                "duplicates, conflicting kinds and unknown extensions have no safe reorder rule"
            );
        }
    }
}
pub const GLOSSARY_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/glossaryDocument";
pub const GLOSSARY_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml";

pub fn validate_glossary_part(content_type: &str, bytes: &[u8]) -> Result<(), String> {
    use crate::document_custom_xml as opc;
    let (text, _, _) =
        opc::decode_xml_text(bytes, crate::document_drawing_package::MAX_PART_BYTES)?;
    let (name, namespace) = opc::xml_root_identity(&text)?;
    if name == "glossaryDocument"
        && content_type.eq_ignore_ascii_case(GLOSSARY_CONTENT_TYPE)
        && matches!(
            namespace.as_deref(),
            Some(
                "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                    | "http://purl.oclc.org/ooxml/wordprocessingml/main"
            )
        )
    {
        return Ok(());
    }
    Err("The glossary relationship must address Word glossary XML".into())
}
