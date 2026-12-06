//! Native watermark carriers have their own source proof. An unchanged story
//! can keep its complete source; an edited story keeps the proved carriers at
//! their real paragraph/cell owners and writes the current editable content.
use super::super::{get, source_xml};
use crate::ExportError;
use serde_json::{Value, json};
use std::collections::BTreeMap;

#[path = "docx_story_native_watermark_edit.rs"]
mod edit;
pub(super) use edit::write_retained;

const VML: &str = "urn:schemas-microsoft-com:vml";
const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const MAX_SOURCE: usize = 16 * 1024 * 1024;

fn key(node: &source_xml::Element) -> Value {
    let mut attributes = node
        .attributes
        .iter()
        .filter(|value| value.namespace != source_xml::XMLNS_NAMESPACE)
        .map(|value| (&value.namespace, &value.local, &value.value))
        .collect::<Vec<_>>();
    attributes.sort();
    let content = node
        .content
        .iter()
        .map(|item| match item {
            source_xml::Content::Text(text) => json!([0, text]),
            source_xml::Content::Element(child) => json!([1, key(child)]),
        })
        .collect::<Vec<_>>();
    json!([node.namespace, node.local, attributes, content])
}
fn native_objects(node: &source_xml::Element, result: &mut Vec<Value>) {
    if node.namespace == MC && node.local == "AlternateContent" {
        result.push(key(node));
    }
    if node.namespace == VML && node.local == "shape" || node.is_word("drawing") {
        result.push(key(node));
        // A drawing's nested shapes are part of that complete drawing proof.
        if node.is_word("drawing") {
            return;
        }
    }
    for child in node.children() {
        native_objects(child, result);
    }
}

/// Match the JS baseline without serializing the complete story a second time.
fn blocks_fingerprint(value: &Value) -> Result<String, ExportError> {
    struct Hash(u64);
    impl Hash {
        fn write(&mut self, text: &str) {
            for byte in text.bytes() {
                self.0 = (self.0 ^ u64::from(byte)).wrapping_mul(0x100000001b3);
            }
        }
        fn value(&mut self, value: &Value, depth: usize) -> Result<(), ExportError> {
            if depth > 128 {
                return Err(ExportError::invalid("原生水印内容区指纹超过结构深度预算。"));
            }
            match value {
                Value::Null => self.write("null"),
                Value::Bool(value) => self.write(if *value { "true" } else { "false" }),
                Value::String(value) => self.write(
                    &serde_json::to_string(value)
                        .map_err(|error| ExportError::invalid(error.to_string()))?,
                ),
                Value::Number(number) => {
                    let number = number
                        .as_f64()
                        .filter(|number| number.is_finite())
                        .ok_or_else(|| ExportError::invalid("原生水印内容区指纹包含无效数值。"))?;
                    if number == 0.0 {
                        self.write("0");
                    } else {
                        self.write(ryu_js::Buffer::new().format_finite(number));
                    }
                }
                Value::Array(values) => {
                    self.write("[");
                    for (index, value) in values.iter().enumerate() {
                        if index > 0 {
                            self.write(",");
                        }
                        self.value(value, depth + 1)?;
                    }
                    self.write("]");
                }
                Value::Object(values) => {
                    let mut keys = values.keys().collect::<Vec<_>>();
                    keys.sort_by(|left, right| left.encode_utf16().cmp(right.encode_utf16()));
                    self.write("{");
                    for (index, key) in keys.into_iter().enumerate() {
                        if index > 0 {
                            self.write(",");
                        }
                        self.write(
                            &serde_json::to_string(key)
                                .map_err(|error| ExportError::invalid(error.to_string()))?,
                        );
                        self.write(":");
                        self.value(&values[key], depth + 1)?;
                    }
                    self.write("}");
                }
            }
            Ok(())
        }
    }
    let mut hash = Hash(0xcbf29ce484222325);
    hash.value(value, 0)?;
    Ok(format!("{:016x}", hash.0))
}

#[derive(Default)]
pub(crate) struct NativeWatermarkStories {
    parts: BTreeMap<String, Vec<Value>>,
}
impl NativeWatermarkStories {
    pub fn new(model: &Value) -> Result<Self, ExportError> {
        let source = get(
            get(
                get(get(model, "metadata"), "nativeDocumentWatermarkSource"),
                "nativeSource",
            ),
            "retained",
        );
        if source.is_null() {
            return Ok(Self::default());
        }
        let entries = source
            .as_array()
            .filter(|entries| entries.len() <= 4096)
            .ok_or_else(|| ExportError::invalid("原生水印保留来源列表无效。"))?;
        let mut result = Self::default();
        let mut bytes = 0usize;
        for entry in entries {
            let part = get(entry, "partName")
                .as_str()
                .ok_or_else(|| ExportError::invalid("原生水印保留来源缺少真实内容区。"))?;
            let part = office_io_common::document_custom_xml::part_name_key(part)
                .map_err(ExportError::invalid)?;
            let xml = get(entry, "sourceXml")
                .as_str()
                .ok_or_else(|| ExportError::invalid("原生水印保留来源 XML 缺失。"))?;
            bytes = bytes
                .checked_add(xml.len())
                .filter(|bytes| *bytes <= MAX_SOURCE)
                .ok_or_else(|| ExportError::invalid("原生水印保留来源超过预算。"))?;
            let mut root = source_xml::parse_xml(xml, true).map_err(ExportError::invalid)?;
            source_xml::canonicalize_office_namespaces(&mut root).map_err(ExportError::invalid)?;
            if root.local != "nativeWatermarkSource" || !root.namespace.is_empty() {
                return Err(ExportError::invalid("原生水印保留来源根节点无效。"));
            }
            let body = |node: &source_xml::Element| {
                node.namespace == VML && node.local == "shape"
                    || node.is_word("drawing")
                    || node.namespace == MC && node.local == "AlternateContent"
            };
            let bodies = root
                .children()
                .filter(|node| body(node))
                .collect::<Vec<_>>();
            if bodies.len() != 1
                || root.children().any(|node| {
                    !body(node) && !(node.namespace == VML && node.local == "shapetype")
                })
            {
                return Err(ExportError::invalid(
                    "原生水印保留来源必须绑定一个完整 VML shape、w:drawing 或 AlternateContent。",
                ));
            }
            let proofs = vec![key(bodies[0])];
            result.parts.entry(part).or_default().extend(proofs);
        }
        Ok(result)
    }

    pub fn unchanged(&self, content: &Value) -> Result<bool, ExportError> {
        let block_source = get(get(content, "metadata"), "officeStoryBlockSource");
        let Some(part) = get(block_source, "partName").as_str() else {
            return Ok(false);
        };
        let part = office_io_common::document_custom_xml::part_name_key(part)
            .map_err(ExportError::invalid)?;
        let Some(proofs) = self.parts.get(&part) else {
            return Ok(false);
        };
        let Some(baseline) = get(block_source, "nativeWatermarkBaseline").as_str() else {
            return Ok(false);
        };
        let blocks = get(content, "blocks");
        if !blocks.is_array() {
            return Ok(false);
        }
        if blocks_fingerprint(blocks)? != baseline {
            return Ok(false);
        }
        let source = get(get(content, "metadata"), "officeSource");
        let Some(xml) = get(source, "xml").as_str() else {
            return Ok(false);
        };
        let mut root = source_xml::parse_xml(xml, true).map_err(ExportError::invalid)?;
        source_xml::canonicalize_office_namespaces(&mut root).map_err(ExportError::invalid)?;
        verify_proofs(&root, proofs)?;
        Ok(true)
    }

    fn source(
        &self,
        content: &Value,
        expected: &str,
    ) -> Result<Option<(String, source_xml::Element, Vec<Value>)>, ExportError> {
        let owner = get(get(content, "metadata"), "officeStoryBlockSource");
        let Some(part) = get(owner, "partName").as_str() else {
            return Ok(None);
        };
        let canonical = office_io_common::document_custom_xml::part_name_key(part)
            .map_err(ExportError::invalid)?;
        let Some(proofs) = self.parts.get(&canonical) else {
            return Ok(None);
        };
        if get(owner, "version").as_u64() != Some(1) {
            return Err(ExportError::invalid("原生水印内容区来源映射版本无效。"));
        }
        let source = get(get(content, "metadata"), "officeSource");
        let xml = get(source, "xml")
            .as_str()
            .ok_or_else(|| ExportError::invalid("原生水印内容区缺少完整来源 XML。"))?;
        let mut root = source_xml::parse_xml(xml, true).map_err(ExportError::invalid)?;
        source_xml::canonicalize_office_namespaces(&mut root).map_err(ExportError::invalid)?;
        if !root.is_word(expected) {
            return Err(ExportError::invalid("原生水印内容区来源根节点无效。"));
        }
        verify_proofs(&root, proofs)?;
        Ok(Some((part.to_owned(), root, proofs.clone())))
    }
}

fn verify_proofs(root: &source_xml::Element, proofs: &[Value]) -> Result<(), ExportError> {
    let mut actual = Vec::new();
    native_objects(root, &mut actual);
    for (index, proof) in proofs.iter().enumerate() {
        if proofs[..index].contains(proof) {
            continue;
        }
        if actual.iter().filter(|value| *value == proof).count()
            != proofs.iter().filter(|value| *value == proof).count()
        {
            return Err(ExportError::invalid(
                "原生水印保留来源与当前内容区 XML 不一致或重复。",
            ));
        }
    }
    Ok(())
}

#[cfg(test)]
#[path = "docx_story_native_watermark_tests.rs"]
mod tests;
