//! Native worksheet protection attributes, matching ONLYOFFICE
//! XlsxFormat/Worksheets/WorksheetChildOther.cpp CSheetProtection.
//! File protection hashes are distinct from application/user authorization.

use std::collections::BTreeMap;

use serde::{Deserialize, Serialize};

use crate::conditional_format_xml::{self as xml, Element};

pub const FLAGS: &[&str] = &[
    "sheet",
    "objects",
    "scenarios",
    "formatCells",
    "formatColumns",
    "formatRows",
    "insertColumns",
    "insertRows",
    "insertHyperlinks",
    "deleteColumns",
    "deleteRows",
    "selectLockedCells",
    "sort",
    "autoFilter",
    "pivotTables",
    "selectUnlockedCells",
    "content",
];

/// Authored booleans retain their absence; native defaults are applied by the
/// capability layer. Source XML preserves namespaced vendor attributes.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct SheetProtection {
    pub version: u32,
    pub flags: BTreeMap<String, bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub legacy_password_hash: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub algorithm_name: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub hash_value: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub salt_value: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub spin_count: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub source_xml: Option<String>,
}

fn invalid() -> String {
    "SHEET_PROTECTION_INVALID: invalid native protection data".into()
}

fn source_node(text: &str) -> Result<Element, String> {
    if text.len() > 64 * 1024 {
        return Err(invalid());
    }
    let root = xml::parse(text)?;
    if root.name != "sheetProtection"
        || !matches!(
            root.namespace.as_str(),
            xml::MAIN_NAMESPACE | xml::STRICT_MAIN_NAMESPACE
        )
        || !root.children.is_empty()
        || !root.text.trim().is_empty()
    {
        return Err(invalid());
    }
    Ok(root)
}

impl SheetProtection {
    /// Check bounds without evaluating or weakening any imported hash.
    pub fn validate(&self) -> Result<(), String> {
        use base64::Engine;
        if self.version != 1
            || self.flags.keys().any(|key| !FLAGS.contains(&key.as_str()))
            || self.legacy_password_hash.as_ref().is_some_and(|value| {
                value.is_empty()
                    || value.len() > 4
                    || !value.bytes().all(|byte| byte.is_ascii_hexdigit())
            })
            || self.algorithm_name.as_ref().is_some_and(|value| {
                value.is_empty() || value.len() > 64 || value.chars().any(char::is_control)
            })
            || self.spin_count.is_some_and(|value| value > 10_000_000)
        {
            return Err(invalid());
        }
        for (value, maximum) in [(&self.hash_value, 128), (&self.salt_value, 256)] {
            if let Some(value) = value {
                if value.is_empty() || value.len() > maximum * 2 {
                    return Err(invalid());
                }
                let bytes = base64::prelude::BASE64_STANDARD
                    .decode(value)
                    .map_err(|_| invalid())?;
                if bytes.is_empty() || bytes.len() > maximum {
                    return Err(invalid());
                }
            }
        }
        if let Some(text) = &self.source_xml {
            source_node(text)?;
        }
        Ok(())
    }

    /// Read a detached native element, keeping the actual hash and restrictions.
    pub fn from_xml(text: &str) -> Result<Self, String> {
        let root = source_node(text)?;
        let mut flags = BTreeMap::new();
        for &key in FLAGS {
            if let Some(value) = root.attribute_ns("", key) {
                flags.insert(
                    key.into(),
                    match value {
                        "1" | "true" => true,
                        "0" | "false" => false,
                        _ => return Err(invalid()),
                    },
                );
            }
        }
        let string = |key| root.attribute_ns("", key).map(String::from);
        let result = Self {
            version: 1,
            flags,
            legacy_password_hash: string("password"),
            algorithm_name: string("algorithmName"),
            hash_value: string("hashValue"),
            salt_value: string("saltValue"),
            spin_count: string("spinCount")
                .map(|value| value.parse().map_err(|_| invalid()))
                .transpose()?,
            source_xml: Some(text.into()),
        };
        result.validate()?;
        Ok(result)
    }

    /// Project the current typed state; stale source attributes never reappear
    /// after an explicit clear. Vendor attributes and namespaces stay intact.
    pub fn to_xml(&self) -> Result<String, String> {
        self.validate()?;
        let mut root = match &self.source_xml {
            Some(text) => source_node(text)?,
            None => Element::new(xml::MAIN_NAMESPACE, "sheetProtection"),
        };
        // XLSX writer emits transitional parts, including imported strict files.
        root.namespace = xml::MAIN_NAMESPACE.into();
        let prefix = root
            .qualified_name
            .split_once(':')
            .map(|(prefix, _)| prefix.to_owned());
        root.set_attr(
            &prefix
                .map(|prefix| format!("xmlns:{prefix}"))
                .unwrap_or("xmlns".into()),
            xml::MAIN_NAMESPACE,
        );
        for &key in FLAGS {
            root.remove_attr(key);
        }
        for (key, value) in &self.flags {
            root.set_attr(key, if *value { "1" } else { "0" });
        }
        for (key, value) in [
            ("password", &self.legacy_password_hash),
            ("algorithmName", &self.algorithm_name),
            ("hashValue", &self.hash_value),
            ("saltValue", &self.salt_value),
        ] {
            root.remove_attr(key);
            if let Some(value) = value {
                root.set_attr(key, value);
            }
        }
        root.remove_attr("spinCount");
        if let Some(value) = self.spin_count {
            root.set_attr("spinCount", value.to_string());
        }
        Ok(root.render())
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn flags_hashes_and_unknown_attributes_survive_native_projection() {
        let source = r#"<s:sheetProtection xmlns:s="http://purl.oclc.org/ooxml/spreadsheetml/main" xmlns:v="urn:vendor" v:tag="keep" sheet="1" formatRows="0" password="ABCD"/>"#;
        let mut state = super::SheetProtection::from_xml(source).expect("valid source");
        assert_eq!(state.flags.get("sheet"), Some(&true));
        assert_eq!(state.flags.get("formatRows"), Some(&false));
        state.legacy_password_hash = None;
        let saved = state.to_xml().expect("project source");
        assert!(
            !saved.contains("password="),
            "cleared hash cannot return from source XML"
        );
        assert!(saved.contains("v:tag=\"keep\""), "vendor attributes remain");
        assert!(
            saved.contains(super::xml::MAIN_NAMESPACE),
            "writer uses transitional namespace"
        );
    }
}
