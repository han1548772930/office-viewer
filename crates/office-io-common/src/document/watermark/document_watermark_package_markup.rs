//! Structural evidence for XML that has no verified Office normalization rule.

use crate::conditional_format_xml::{Content, Element};
use crate::document_watermark;
use crate::sheet_watermark;

const WORD: &str = document_watermark::WORD_NS;
const XMLNS: &str = "http://www.w3.org/2000/xmlns/";
const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

fn encode(output: &mut String, value: &str) {
    output.push_str(&format!("{}:{value}", value.len()));
}

pub(crate) fn attributes(node: &Element) -> impl Iterator<Item = (&str, &str, &str)> {
    node.attrs.iter().filter_map(|(qualified, value)| {
        let namespace = node
            .attribute_namespaces
            .get(qualified)
            .map_or("", String::as_str);
        let local = qualified.rsplit(':').next().unwrap_or(qualified);
        (namespace != XMLNS).then_some((namespace, local, value.as_str()))
    })
}

/// Validate optional Office metadata without dropping extension attributes,
/// author text, comments or processing instructions from a skipped container.
pub(crate) fn plain_container(node: &Element, allowed: &[(&str, &str)]) -> bool {
    node.text.trim().is_empty()
        && node
            .content
            .iter()
            .all(|item| matches!(item, Content::Child(_) | Content::Text(_)))
        && attributes(node).all(|(namespace, name, _)| allowed.contains(&(namespace, name)))
}

/// Check an empty, typed leaf before treating it as a redundant Office value.
pub(crate) fn plain_leaf(node: &Element, allowed: &[&str]) -> bool {
    node.children.is_empty()
        && node.text.trim().is_empty()
        && node
            .content
            .iter()
            .all(|item| matches!(item, Content::Text(_)))
        && attributes(node).all(|(namespace, name, _)| namespace == WORD && allowed.contains(&name))
}

/// Unlike the legacy native hash, this evidence retains comments and processing
/// instructions in unknown extensions as well as resolved names and text order.
pub(crate) fn opaque_fingerprint(node: &Element) -> String {
    fn visit(node: &Element, output: &mut String) {
        encode(output, &node.namespace);
        encode(output, &node.name);
        let mut attrs = attributes(node).collect::<Vec<_>>();
        attrs.sort();
        for (namespace, name, value) in attrs {
            encode(output, namespace);
            encode(output, name);
            encode(output, value);
        }
        output.push('|');
        for item in &node.content {
            match item {
                Content::Child(index) => {
                    if let Some(child) = node.children.get(*index) {
                        visit(child, output);
                    }
                }
                Content::Text(value) if node.children.is_empty() || !value.trim().is_empty() => {
                    encode(output, "text");
                    encode(output, value);
                }
                Content::Comment(value) => {
                    encode(output, "comment");
                    encode(output, value);
                }
                Content::Instruction(value) => {
                    encode(output, "instruction");
                    encode(output, value);
                }
                Content::Text(_) => {}
            }
        }
        output.push('/');
    }
    let mut value = String::new();
    visit(node, &mut value);
    sheet_watermark::media_fingerprint(value.as_bytes())
}

/// Preserve every attribute/content item outside a container's verified schema.
pub(crate) fn unknown_frame(node: &Element, children: &[&str], allowed: &[&str]) -> Vec<String> {
    let mut result = Vec::new();
    for (namespace, name, value) in attributes(node) {
        if namespace == MC && name == "Ignorable" || namespace == WORD && allowed.contains(&name) {
            continue;
        }
        result.push(format!(
            "{}:{}:attribute:{namespace}:{name}:{}:{value}",
            node.namespace,
            node.name,
            value.len()
        ));
    }
    for item in &node.content {
        let value = match item {
            Content::Child(index) => node
                .children
                .get(*index)
                .filter(|child| child.namespace != WORD || !children.contains(&child.name.as_str()))
                .map(opaque_fingerprint),
            Content::Text(value) if !value.trim().is_empty() => {
                Some(format!("text:{}:{value}", value.len()))
            }
            Content::Comment(value) => Some(format!("comment:{}:{value}", value.len())),
            Content::Instruction(value) => Some(format!("instruction:{}:{value}", value.len())),
            Content::Text(_) => None,
        };
        if let Some(value) = value {
            result.push(format!("{}:{}:content:{value}", node.namespace, node.name));
        }
    }
    result.sort();
    result
}
