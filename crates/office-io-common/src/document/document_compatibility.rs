//! Authored Word compatibility settings shared by import and export.

use crate::conditional_format_xml::{self as native, Element};
use serde::{Deserialize, Serialize};

const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const STRICT_WORD: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
const OFFICE_WORD: &str = "http://schemas.microsoft.com/office/word";

/// Effective compatibility mode and the remaining native compatibility options.
/// An absent mode keeps the Word/ONLYOFFICE legacy default, rather than upgrading.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct DocumentCompatibility {
    pub version: u32,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub mode: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub source_xml: Option<String>,
}

fn normalize_word_namespace(node: &mut Element) {
    if node.namespace == STRICT_WORD {
        node.namespace = WORD.into();
    }
    for namespace in node.attribute_namespaces.values_mut() {
        if namespace == STRICT_WORD {
            *namespace = WORD.into();
        }
    }
    for (key, value) in &mut node.attrs {
        if (key == "xmlns" || key.starts_with("xmlns:")) && value == STRICT_WORD {
            *value = WORD.into();
        }
    }
    for child in &mut node.children {
        normalize_word_namespace(child);
    }
}

fn parse(xml: &str, root_name: &str) -> Result<Element, String> {
    let mut root = native::parse(xml)?;
    normalize_word_namespace(&mut root);
    if !root.is(WORD, root_name) {
        return Err(format!(
            "DOCX_COMPATIBILITY_INVALID: expected Word {root_name}"
        ));
    }
    Ok(root)
}

fn is_mode(node: &Element) -> bool {
    node.is(WORD, "compatSetting")
        && node.attribute_ns(WORD, "name") == Some("compatibilityMode")
        && node.attribute_ns(WORD, "uri") == Some(OFFICE_WORD)
}

fn mode(root: &Element) -> Result<Option<u32>, String> {
    let mut matches = root.children.iter().filter(|node| is_mode(node));
    let Some(node) = matches.next() else {
        return Ok(None);
    };
    if matches.next().is_some() {
        return Err("DOCX_COMPATIBILITY_INVALID: duplicate compatibility mode".into());
    }
    node.attribute_ns(WORD, "val")
        .and_then(|value| value.parse().ok())
        .map(Some)
        .ok_or_else(|| "DOCX_COMPATIBILITY_INVALID: mode must be an unsigned integer".into())
}

/// Capture the compatibility subtree from the same package used by the reader.
/// This retains unrelated settings and namespace context; no package is reopened.
pub fn from_settings(xml: Option<&str>) -> Result<DocumentCompatibility, String> {
    let mut result = DocumentCompatibility {
        version: 1,
        mode: None,
        source_xml: None,
    };
    let Some(xml) = xml else {
        return Ok(result);
    };
    let root = parse(xml, "settings")?;
    let mut matches = root.children.iter().filter(|node| node.is(WORD, "compat"));
    let Some(compat) = matches.next() else {
        return Ok(result);
    };
    if matches.next().is_some() {
        return Err("DOCX_COMPATIBILITY_INVALID: duplicate compatibility container".into());
    }
    result.mode = mode(compat)?;
    let detached = root.detached_child(compat);
    detached.validate_fragment()?;
    result.source_xml = Some(detached.render());
    Ok(result)
}

/// Overlay the authored mode while retaining other compatibility properties.
/// An explicitly absent mode removes only that setting; malformed source fails.
pub fn to_xml(value: &DocumentCompatibility) -> Result<String, String> {
    if value.version != 1 {
        return Err("DOCX_COMPATIBILITY_INVALID: unsupported contract version".into());
    }
    let mut root = match &value.source_xml {
        Some(xml) => parse(xml, "compat")?,
        None => Element::prefixed(WORD, "w", "compat"),
    };
    mode(&root)?;
    let mut replacement = Vec::new();
    if let Some(value) = value.mode {
        let mut setting = root
            .children
            .iter()
            .find(|node| is_mode(node))
            .cloned()
            .unwrap_or_else(|| Element::prefixed(WORD, "w", "compatSetting"));
        // Reuse an authored prefix; never create duplicate expanded attributes.
        for (local, value) in [
            ("name", "compatibilityMode".into()),
            ("uri", OFFICE_WORD.into()),
            ("val", value.to_string()),
        ] {
            let name = setting
                .attrs
                .keys()
                .find(|key| {
                    key.rsplit(':').next() == Some(local)
                        && setting.attribute_namespaces.get(*key).map(String::as_str) == Some(WORD)
                })
                .cloned()
                .unwrap_or_else(|| format!("w:{local}"));
            setting.set_attr_ns(WORD, &name, value);
        }
        replacement.push(setting);
    }
    root.replace_children(is_mode, replacement);
    root.validate_fragment()?;
    Ok(root.render())
}

#[cfg(test)]
#[path = "document_compatibility_tests.rs"]
mod tests;
