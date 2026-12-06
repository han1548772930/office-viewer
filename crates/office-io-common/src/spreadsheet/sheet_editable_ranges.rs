//! Native editable ranges (`protectedRanges`), separate from application ACLs.
//! Format reference: ONLYOFFICE WorksheetChildOther.cpp (CProtectedRange);
//! origin and license: third_party/onlyoffice-sheet-protection.

use std::collections::BTreeSet;

use serde::{Deserialize, Serialize};

use crate::conditional_format_xml::{self as xml, Element};
use crate::sheet_native_protection::SheetProtection;
use crate::workbook_native_protection::ProtectionCredential;

/// [MS-XLSX] 2.2.4.12 Worksheet, Office 2010 protected ranges.
pub const EXTENSION_URI: &str = "{FC87AEE6-9EDD-4A0A-B7FB-166176984837}";

const MAX_RULES: usize = 1024;
const MAX_RECTS: usize = 128;
const MAX_SOURCE: usize = 64 * 1024;
const PASSWORD_ATTRIBUTES: &[&str] = &[
    "password",
    "algorithmName",
    "hashValue",
    "saltValue",
    "spinCount",
];

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct EditableRangeRect {
    pub start_row: u32,
    pub end_row: u32,
    pub start_col: u16,
    pub end_col: u16,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct EditableRange {
    pub name: String,
    pub ranges: Vec<EditableRangeRect>,
    #[serde(default, skip_serializing_if = "is_false")]
    pub extended: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub credential: Option<ProtectionCredential>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub security_descriptors: Vec<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub source_xml: Option<String>,
}

fn is_false(value: &bool) -> bool {
    !*value
}

fn invalid() -> String {
    "SHEET_EDITABLE_RANGES_INVALID: invalid native editable range or source".into()
}

fn cell(reference: &str) -> Option<(u32, u16)> {
    let bytes = reference.strip_prefix('$').unwrap_or(reference).as_bytes();
    let split = bytes.iter().position(|byte| !byte.is_ascii_alphabetic())?;
    if !(1..=3).contains(&split) {
        return None;
    }
    let col = bytes[..split].iter().fold(0u16, |col, byte| {
        col * 26 + u16::from(byte.to_ascii_uppercase() - b'A' + 1)
    });
    let row = std::str::from_utf8(&bytes[split..]).ok()?;
    let row = row.strip_prefix('$').unwrap_or(row);
    if row.is_empty() || row.len() > 7 || !row.bytes().all(|byte| byte.is_ascii_digit()) {
        return None;
    }
    let row = row.parse::<u32>().ok()?;
    ((1..=1_048_576).contains(&row) && (1..=16_384).contains(&col)).then(|| (row - 1, col - 1))
}

fn parse_rect(reference: &str) -> Result<EditableRangeRect, String> {
    let (first, last) = reference.split_once(':').unwrap_or((reference, reference));
    let (start_row, start_col) = cell(first).ok_or_else(invalid)?;
    let (end_row, end_col) = cell(last).ok_or_else(invalid)?;
    let rect = EditableRangeRect {
        start_row,
        end_row,
        start_col,
        end_col,
    };
    rect.validate()?;
    Ok(rect)
}

fn cell_ref(row: u32, col: u16) -> String {
    let mut digits = [0; 3];
    let (mut position, mut col) = (digits.len(), col + 1);
    while col != 0 {
        position -= 1;
        col -= 1;
        digits[position] = b'A' + (col % 26) as u8;
        col /= 26;
    }
    format!(
        "{}{}",
        String::from_utf8_lossy(&digits[position..]),
        row + 1
    )
}

impl EditableRangeRect {
    fn validate(&self) -> Result<(), String> {
        if self.start_row > self.end_row
            || self.end_row >= 1_048_576
            || self.start_col > self.end_col
            || self.end_col >= 16_384
        {
            return Err(invalid());
        }
        Ok(())
    }

    fn reference(&self) -> String {
        let first = cell_ref(self.start_row, self.start_col);
        if self.start_row == self.end_row && self.start_col == self.end_col {
            return first;
        }
        format!("{first}:{}", cell_ref(self.end_row, self.end_col))
    }
}

fn ordinary(node: &Element, name: &str) -> bool {
    node.name == name
        && matches!(
            node.namespace.as_str(),
            xml::MAIN_NAMESPACE | xml::STRICT_MAIN_NAMESPACE
        )
}

impl EditableRange {
    fn validate(&self) -> Result<(), String> {
        if self.name.trim().is_empty()
            || self.name.encode_utf16().count() > 255
            || self.name.chars().any(char::is_control)
            || self.ranges.is_empty()
            || self.ranges.len() > MAX_RECTS
            || self.security_descriptors.len() > 64
            || self
                .security_descriptors
                .iter()
                .map(String::len)
                .sum::<usize>()
                > MAX_SOURCE
            || self
                .source_xml
                .as_ref()
                .is_some_and(|source| source.len() > MAX_SOURCE)
        {
            return Err(invalid());
        }
        for rect in &self.ranges {
            rect.validate()?;
        }
        if let Some(credential) = &self.credential {
            credential.sheet().validate()?;
        }
        Ok(())
    }

    fn from_element(node: &Element, extended: bool) -> Result<Self, String> {
        if extended && !node.is(xml::X14_NAMESPACE, "protectedRange")
            || !extended && !ordinary(node, "protectedRange")
        {
            return Err(invalid());
        }
        let references = if extended {
            let mut refs = node
                .children
                .iter()
                .filter(|child| child.is(xml::XM_NAMESPACE, "sqref"));
            let first = refs.next().ok_or_else(invalid)?;
            if refs.next().is_some() || !first.children.is_empty() {
                return Err(invalid());
            }
            first.text.as_str()
        } else {
            node.attribute_ns("", "sqref").ok_or_else(invalid)?
        };
        let ranges = references
            .split_ascii_whitespace()
            .take(MAX_RECTS + 1)
            .map(parse_rect)
            .collect::<Result<_, _>>()?;
        let name = node
            .attribute_ns("", "name")
            .ok_or_else(invalid)?
            .to_owned();
        let mut projected = Element::new(xml::MAIN_NAMESPACE, "sheetProtection");
        projected.set_attr("xmlns", xml::MAIN_NAMESPACE);
        for &attribute in PASSWORD_ATTRIBUTES {
            if let Some(value) = node.attribute_ns("", attribute) {
                projected.set_attr(attribute, value);
            }
        }
        let credential = if projected.attrs.len() > 1 {
            Some(ProtectionCredential::from_sheet(SheetProtection::from_xml(
                &projected.render(),
            )?))
        } else {
            None
        };
        let mut security_descriptors = node
            .attribute_ns("", "securityDescriptor")
            .into_iter()
            .map(str::to_owned)
            .collect::<Vec<_>>();
        security_descriptors.extend(
            node.children
                .iter()
                .filter(|child| ordinary(child, "securityDescriptor"))
                .map(|child| child.text.clone()),
        );
        let entry = Self {
            name,
            ranges,
            extended,
            credential,
            security_descriptors,
            source_xml: Some(node.render()),
        };
        entry.validate()?;
        Ok(entry)
    }

    fn element(&self) -> Result<Element, String> {
        self.validate()?;
        let namespace = if self.extended {
            xml::X14_NAMESPACE
        } else {
            xml::MAIN_NAMESPACE
        };
        let mut node = self
            .source_xml
            .as_ref()
            .map(|source| xml::parse(source))
            .transpose()?
            .unwrap_or_else(|| Element::new(namespace, "protectedRange"));
        if self.extended && !node.is(xml::X14_NAMESPACE, "protectedRange")
            || !self.extended && !ordinary(&node, "protectedRange")
        {
            return Err(invalid());
        }
        node.namespace = namespace.into();
        let xmlns = node
            .qualified_name
            .split_once(':')
            .map(|(prefix, _)| format!("xmlns:{prefix}"))
            .unwrap_or_else(|| "xmlns".into());
        node.set_attr(&xmlns, namespace);
        node.set_attr("name", &self.name);
        let references = self
            .ranges
            .iter()
            .map(EditableRangeRect::reference)
            .collect::<Vec<_>>()
            .join(" ");
        if self.extended {
            if self.security_descriptors.len() > 1 {
                return Err(invalid());
            }
            let mut child = Element::prefixed(xml::XM_NAMESPACE, "xm", "sqref");
            child.set_attr("xmlns:xm", xml::XM_NAMESPACE);
            child.set_text(references);
            node.replace_children(|child| child.is(xml::XM_NAMESPACE, "sqref"), vec![child]);
        } else {
            node.set_attr("sqref", references);
        }
        let password = self
            .credential
            .as_ref()
            .map(|credential| credential.sheet().to_xml())
            .transpose()?
            .map(|text| xml::parse(&text))
            .transpose()?;
        for &attribute in PASSWORD_ATTRIBUTES {
            node.remove_attr(attribute);
            if let Some(value) = password
                .as_ref()
                .and_then(|record| record.attribute_ns("", attribute))
            {
                node.set_attr(attribute, value);
            }
        }
        node.remove_attr("securityDescriptor");
        if self.extended {
            if let Some(descriptor) = self.security_descriptors.first() {
                node.set_attr("securityDescriptor", descriptor);
            }
            return Ok(node);
        }
        // Normalize the descriptor attribute variant to the ISO descriptor
        // children. These strings stay opaque, not app user identifiers.
        let replacement = self
            .security_descriptors
            .iter()
            .map(|descriptor| {
                let mut child = Element::new(xml::MAIN_NAMESPACE, "securityDescriptor");
                child.set_attr("xmlns", xml::MAIN_NAMESPACE);
                child.set_text(descriptor);
                child
            })
            .collect();
        node.replace_children(|child| ordinary(child, "securityDescriptor"), replacement);
        Ok(node)
    }
}

fn validate_names(entries: &[EditableRange]) -> Result<(), String> {
    let mut names = BTreeSet::new();
    if entries.len() > MAX_RULES
        || entries
            .iter()
            .any(|entry| !names.insert((entry.extended, entry.name.to_lowercase())))
    {
        return Err(invalid());
    }
    Ok(())
}

/// Decode bounded SpreadsheetML and Office 2010 containers from the worksheet.
pub fn read(
    ordinary_root: Option<&Element>,
    extension: Option<&Element>,
) -> Result<Vec<EditableRange>, String> {
    let mut entries = Vec::new();
    let extended_root = extension
        .map(|ext| {
            let mut containers = ext
                .children
                .iter()
                .filter(|node| node.is(xml::X14_NAMESPACE, "protectedRanges"));
            let root = containers.next().ok_or_else(invalid)?;
            if containers.next().is_some() {
                return Err(invalid());
            }
            Ok(ext.detached_child(root))
        })
        .transpose()?;
    for (extended, root) in [(false, ordinary_root), (true, extended_root.as_ref())] {
        let Some(root) = root else {
            continue;
        };
        if !extended && !ordinary(root, "protectedRanges")
            || entries.len() + root.children.len() > MAX_RULES
        {
            return Err(invalid());
        }
        for child in &root.children {
            entries.push(EditableRange::from_element(
                &root.detached_child(child),
                extended,
            )?);
        }
    }
    validate_names(&entries)?;
    Ok(entries)
}

/// Project the current ranges and credentials, never the stale source values.
/// Returns the worksheet element and extLst extension (in schema order).
pub fn write(entries: &[EditableRange]) -> Result<(String, String), String> {
    validate_names(entries)?;
    let mut ordinary = Element::new(xml::MAIN_NAMESPACE, "protectedRanges");
    ordinary.set_attr("xmlns", xml::MAIN_NAMESPACE);
    let mut extended = Element::new(xml::X14_NAMESPACE, "protectedRanges");
    extended.set_attr("xmlns", xml::X14_NAMESPACE);
    for entry in entries {
        if entry.extended {
            extended.push(entry.element()?);
        } else {
            ordinary.push(entry.element()?);
        }
    }
    if ordinary.rendered_size() + extended.rendered_size() > 4 * 1024 * 1024 {
        return Err(invalid());
    }
    let sheet_xml = if ordinary.children.is_empty() {
        String::new()
    } else {
        ordinary.render()
    };
    let extension_xml = if extended.children.is_empty() {
        String::new()
    } else {
        let mut extension = Element::new(xml::MAIN_NAMESPACE, "ext");
        extension.set_attr("uri", EXTENSION_URI);
        extension.push(extended);
        extension.render()
    };
    Ok((sheet_xml, extension_xml))
}
