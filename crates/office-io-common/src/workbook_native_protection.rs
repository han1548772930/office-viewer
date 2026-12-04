//! Native workbookProtection, following ONLYOFFICE WorkbookPr.cpp.
//! Source and license: third_party/onlyoffice-sheet-protection.
use std::collections::BTreeMap;

use serde::{Deserialize, Serialize};

use crate::conditional_format_xml::{self as xml, Element};
use crate::sheet_native_protection::SheetProtection;

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct ProtectionCredential {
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
}

const CREDENTIAL_FIELDS: &[(&str, &str)] = &[
    ("password", "Password"),
    ("algorithmName", "AlgorithmName"),
    ("hashValue", "HashValue"),
    ("saltValue", "SaltValue"),
    ("spinCount", "SpinCount"),
];
const FLAGS: &[(&str, &str)] = &[
    ("structure", "lockStructure"),
    ("windows", "lockWindows"),
    ("revisions", "lockRevision"),
];

impl ProtectionCredential {
    pub(crate) fn sheet(&self) -> SheetProtection {
        SheetProtection {
            version: 1,
            flags: BTreeMap::new(),
            legacy_password_hash: self.legacy_password_hash.clone(),
            algorithm_name: self.algorithm_name.clone(),
            hash_value: self.hash_value.clone(),
            salt_value: self.salt_value.clone(),
            spin_count: self.spin_count,
            source_xml: None,
        }
    }
    pub(crate) fn from_sheet(value: SheetProtection) -> Self {
        Self {
            legacy_password_hash: value.legacy_password_hash,
            algorithm_name: value.algorithm_name,
            hash_value: value.hash_value,
            salt_value: value.salt_value,
            spin_count: value.spin_count,
        }
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct WorkbookProtection {
    pub version: u32,
    pub flags: BTreeMap<String, bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub workbook: Option<ProtectionCredential>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub revisions: Option<ProtectionCredential>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub source_xml: Option<String>,
}

fn invalid() -> String {
    "WORKBOOK_PROTECTION_INVALID: invalid native protection".into()
}
fn source(text: &str) -> Result<Element, String> {
    if text.len() > 64 * 1024 {
        return Err(invalid());
    }
    let node = xml::parse(text)?;
    if node.name != "workbookProtection"
        || !matches!(
            node.namespace.as_str(),
            xml::MAIN_NAMESPACE | xml::STRICT_MAIN_NAMESPACE
        )
        || !node.children.is_empty()
        || !node.text.trim().is_empty()
    {
        return Err(invalid());
    }
    Ok(node)
}

impl WorkbookProtection {
    /// Parse the two independent credentials without downgrading either hash.
    pub fn from_xml(text: &str) -> Result<Self, String> {
        let node = source(text)?;
        let mut flags = BTreeMap::new();
        for &(key, name) in FLAGS {
            if let Some(value) = node.attribute_ns("", name) {
                flags.insert(
                    key.into(),
                    match value {
                        "true" | "1" => true,
                        "false" | "0" => false,
                        _ => return Err(invalid()),
                    },
                );
            }
        }
        let credential = |prefix: &str| -> Result<Option<ProtectionCredential>, String> {
            let mut sheet = Element::new(xml::MAIN_NAMESPACE, "sheetProtection");
            sheet.set_attr("xmlns", xml::MAIN_NAMESPACE);
            let mut found = false;
            for &(key, suffix) in CREDENTIAL_FIELDS {
                if let Some(value) = node.attribute_ns("", &format!("{prefix}{suffix}")) {
                    sheet.set_attr(key, value);
                    found = true;
                }
            }
            if !found {
                return Ok(None);
            }
            Ok(Some(ProtectionCredential::from_sheet(
                SheetProtection::from_xml(&sheet.render())?,
            )))
        };
        Ok(Self {
            version: 1,
            flags,
            workbook: credential("workbook")?,
            revisions: credential("revisions")?,
            source_xml: Some(text.into()),
        })
    }
    /// Validate and project typed state while retaining vendor attributes.
    pub fn to_xml(&self) -> Result<String, String> {
        if self.version != 1
            || self
                .flags
                .keys()
                .any(|key| !FLAGS.iter().any(|(allowed, _)| key == allowed))
        {
            return Err(invalid());
        }
        let mut node = match &self.source_xml {
            Some(text) => source(text)?,
            None => Element::new(xml::MAIN_NAMESPACE, "workbookProtection"),
        };
        node.namespace = xml::MAIN_NAMESPACE.into();
        let name = node
            .qualified_name
            .split_once(':')
            .map(|(prefix, _)| format!("xmlns:{prefix}"))
            .unwrap_or_else(|| "xmlns".into());
        node.set_attr(&name, xml::MAIN_NAMESPACE);
        for &(key, name) in FLAGS {
            node.remove_attr(name);
            if let Some(value) = self.flags.get(key) {
                node.set_attr(name, if *value { "1" } else { "0" });
            }
        }
        for (prefix, credential) in [("workbook", &self.workbook), ("revisions", &self.revisions)] {
            let sheet = credential
                .as_ref()
                .map(|value| value.sheet().to_xml())
                .transpose()?
                .map(|value| xml::parse(&value))
                .transpose()?;
            for &(key, suffix) in CREDENTIAL_FIELDS {
                let name = format!("{prefix}{suffix}");
                node.remove_attr(&name);
                if let Some(value) = sheet.as_ref().and_then(|node| node.attribute_ns("", key)) {
                    node.set_attr(&name, value);
                }
            }
        }
        Ok(node.render())
    }
}
