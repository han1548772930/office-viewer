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
    /// Native hanging-indent tab policy. Omission preserves retained source;
    /// an explicit false writes the native off value.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_flag"
    )]
    pub no_tab_hang_ind: Option<bool>,
    /// Preserve natural spacing before a manual line break in justified text.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_flag"
    )]
    pub do_not_expand_shift_return: Option<bool>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_flag"
    )]
    pub adjust_line_height_in_table: Option<bool>,
}

fn optional_flag<'de, D: serde::Deserializer<'de>>(value: D) -> Result<Option<bool>, D::Error> {
    bool::deserialize(value).map(Some)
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

fn grid_flag(root: &Element, name: &str) -> Result<Option<bool>, String> {
    let mut matches = root.children.iter().filter(|node| node.is(WORD, name));
    let Some(node) = matches.next() else {
        return Ok(None);
    };
    if matches.next().is_some() {
        return Err(format!(
            "DOCX_COMPATIBILITY_INVALID: duplicate {name} setting"
        ));
    }
    match node.attribute_ns(WORD, "val") {
        None | Some("1" | "true" | "on") => Ok(Some(true)),
        Some("0" | "false" | "off") => Ok(Some(false)),
        _ => Err(format!(
            "DOCX_COMPATIBILITY_INVALID: {name} must be an on/off value"
        )),
    }
}

fn set_word_attribute(node: &mut Element, local: &str, value: impl Into<String>) {
    let name = node
        .attrs
        .keys()
        .find(|key| {
            key.rsplit(':').next() == Some(local)
                && node.attribute_namespaces.get(*key).map(String::as_str) == Some(WORD)
        })
        .cloned()
        .unwrap_or_else(|| format!("w:{local}"));
    node.set_attr_ns(WORD, &name, value);
}

/// Capture the compatibility subtree from the same package used by the reader.
/// This retains unrelated settings and namespace context; no package is reopened.
pub fn from_settings(xml: Option<&str>) -> Result<DocumentCompatibility, String> {
    let mut result = DocumentCompatibility {
        version: 1,
        mode: None,
        source_xml: None,
        no_tab_hang_ind: None,
        do_not_expand_shift_return: None,
        adjust_line_height_in_table: None,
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
    result.no_tab_hang_ind = grid_flag(compat, "noTabHangInd")?;
    result.do_not_expand_shift_return = grid_flag(compat, "doNotExpandShiftReturn")?;
    result.adjust_line_height_in_table = grid_flag(compat, "adjustLineHeightInTable")?;
    let detached = root.detached_child(compat);
    detached.validate_fragment()?;
    result.source_xml = Some(detached.render());
    Ok(result)
}

/// Overlay authored compatibility controls while retaining unrelated properties.
/// An absent mode removes only that setting. An omitted noTabHangInd preserves
/// older snapshots' retained native value; malformed recognized source fails.
pub fn to_xml(value: &DocumentCompatibility) -> Result<String, String> {
    if value.version != 1 {
        return Err("DOCX_COMPATIBILITY_INVALID: unsupported contract version".into());
    }
    let mut root = match &value.source_xml {
        Some(xml) => parse(xml, "compat")?,
        None => Element::prefixed(WORD, "w", "compat"),
    };
    mode(&root)?;
    for (name, flag) in [
        ("noTabHangInd", value.no_tab_hang_ind),
        ("doNotExpandShiftReturn", value.do_not_expand_shift_return),
        ("adjustLineHeightInTable", value.adjust_line_height_in_table),
    ] {
        grid_flag(&root, name)?;
        let Some(value) = flag else { continue };
        let original = root.children.iter().find(|node| node.is(WORD, name));
        let mut setting = original
            .cloned()
            .unwrap_or_else(|| Element::prefixed(WORD, "w", name));
        set_word_attribute(&mut setting, "val", if value { "1" } else { "0" });
        if original.is_some() {
            root.replace_children(|node| node.is(WORD, name), vec![setting]);
        } else {
            root.insert_before(|node| node.is(WORD, "compatSetting"), setting);
        }
    }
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
            set_word_attribute(&mut setting, local, value);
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
