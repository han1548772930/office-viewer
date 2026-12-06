//! Typed, inert resource locators and presentation policy for native embed carriers.

use std::collections::BTreeMap;

use serde::{Deserialize, Serialize};
use serde_json::{Map, Value};

const JSON_BYTES: usize = 4 * 1024 * 1024;

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(crate) struct EmbeddedSource {
    #[serde(rename = "ref")]
    reference: UnitReference,
    unit_type: u8,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    creation_config: Option<Map<String, Value>>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(untagged)]
enum UnitReference {
    Fragment(String),
    Resource(ResourceReference),
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
struct ResourceReference {
    file: ResourceFile,
    unit: ResourceUnit,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    part: Option<ResourcePart>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    extensions: Option<BTreeMap<String, ReferenceField>>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(tag = "kind", rename_all = "lowercase", deny_unknown_fields)]
enum ResourceFile {
    #[serde(rename = "self")]
    Current {},
    Relative {
        path: String,
    },
    Uri {
        uri: String,
    },
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
struct ResourceUnit {
    selector: String,
    #[serde(rename = "type")]
    kind: String,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
struct ResourcePart {
    kind: String,
    // Part selectors are explicitly extensible string/string-array fields.
    // Flattened maps cannot use deny_unknown_fields; their value type and
    // reserved-key validation retain the actual public extension contract.
    #[serde(flatten)]
    selectors: BTreeMap<String, ReferenceField>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(untagged)]
enum ReferenceField {
    Text(String),
    Texts(Vec<String>),
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub(crate) enum EmbeddedInteraction {
    Readonly,
    Interactive,
}

impl EmbeddedInteraction {
    pub(crate) fn as_str(&self) -> &'static str {
        match self {
            Self::Readonly => "readonly",
            Self::Interactive => "interactive",
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(crate) struct EmbeddedSourceMeta {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    render_host: Option<RenderHost>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    vertical_wheel_mode: Option<VerticalWheelMode>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    horizontal_wheel_mode: Option<HorizontalWheelMode>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    floating: Option<DisabledOr<FloatingPolicy>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    tab: Option<DisabledOr<TabPolicy>>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "kebab-case")]
enum RenderHost {
    Dom,
    SheetsDrawingDom,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
enum VerticalWheelMode {
    #[serde(rename = "self")]
    Current,
    Host,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "kebab-case")]
enum HorizontalWheelMode {
    #[serde(rename = "self")]
    Current,
    Host,
    ExpandThenSelf,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(untagged)]
enum DisabledOr<T> {
    Disabled(bool),
    Policy(T),
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
struct FloatingPolicy {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    enabled: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    layout: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    fullscreen: Option<bool>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct TabPolicy {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    enabled: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    container: Option<TabContainer>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    replace_host_menu: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    hide_host_fx_bar: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    lock_host_ribbon: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    thumbnail: Option<bool>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
enum TabContainer {
    #[serde(rename = "sheet-tab")]
    SheetTab,
}

fn valid_text(value: &str) -> bool {
    !value.trim().is_empty() && !value.chars().any(char::is_control)
}

fn valid_field_name(value: &str) -> bool {
    valid_text(value) && !matches!(value, "__proto__" | "constructor" | "prototype")
}

impl EmbeddedSource {
    pub(crate) fn validate(&self) -> Result<(), String> {
        if !matches!(self.unit_type, 1 | 2) {
            return Err("An embedded source requires a Docs or Sheets unit type.".into());
        }
        let valid_reference = match &self.reference {
            UnitReference::Fragment(value) => valid_text(value),
            UnitReference::Resource(reference) => {
                let valid_file = match &reference.file {
                    ResourceFile::Current {} => true,
                    ResourceFile::Relative { path } => valid_text(path),
                    ResourceFile::Uri { uri } => valid_text(uri),
                };
                let valid_part = reference.part.as_ref().is_none_or(|part| {
                    let required: &[&str] = match part.kind.as_str() {
                        "sheet" => &["sheetName"],
                        "range" => &["ref", "sheetName", "range"],
                        "table" => &["tableName"],
                        _ => &[],
                    };
                    valid_text(&part.kind)
                        && part.selectors.keys().all(|key| valid_field_name(key))
                        && required.iter().all(|key| {
                            matches!(part.selectors.get(*key), Some(ReferenceField::Text(value)) if valid_text(value))
                        })
                });
                valid_file
                    && valid_text(&reference.unit.selector)
                    && reference.unit.selector.len() <= 256
                    && valid_text(&reference.unit.kind)
                    && reference.unit.kind.len() <= 256
                    && valid_part
                    && reference
                        .extensions
                        .as_ref()
                        .is_none_or(|extensions| extensions.keys().all(|key| valid_field_name(key)))
            }
        };
        if !valid_reference {
            return Err("An embedded source has an invalid resource locator.".into());
        }
        let value = serde_json::to_value(self).map_err(|error| error.to_string())?;
        validate_json(&value)
    }
}

impl EmbeddedSourceMeta {
    pub(crate) fn validate(&self) -> Result<(), String> {
        if matches!(self.floating, Some(DisabledOr::Disabled(true)))
            || matches!(self.tab, Some(DisabledOr::Disabled(true)))
        {
            return Err("An embedded presentation policy must be false or a typed object.".into());
        }
        if let Some(DisabledOr::Policy(policy)) = &self.floating {
            if policy
                .layout
                .as_ref()
                .is_some_and(|layout| !valid_text(layout))
            {
                return Err("An embedded floating layout has an invalid name.".into());
            }
        }
        Ok(())
    }
}

/// Validates the same finite JSON, depth, node and byte boundary as the browser.
pub(crate) fn validate_json(value: &Value) -> Result<(), String> {
    validate_json_budget(value, JSON_BYTES)
}

pub(crate) fn validate_json_budget(value: &Value, byte_limit: usize) -> Result<(), String> {
    let mut pending = vec![(value, 0_usize)];
    let mut nodes = 0_usize;
    let mut bytes = 0_usize;
    while let Some((value, depth)) = pending.pop() {
        nodes += 1;
        if nodes > 2_000_000 || depth > 64 {
            return Err("Embedded JSON exceeds its node or depth budget.".into());
        }
        match value {
            Value::String(text) => bytes += text.len(),
            Value::Array(values) => pending.extend(values.iter().map(|value| (value, depth + 1))),
            Value::Object(values) => {
                for (key, value) in values {
                    if matches!(key.as_str(), "__proto__" | "constructor" | "prototype") {
                        return Err("Embedded JSON has a reserved object field.".into());
                    }
                    bytes += key.len();
                    pending.push((value, depth + 1));
                }
            }
            Value::Null | Value::Bool(_) | Value::Number(_) => {}
        }
        if bytes > byte_limit {
            return Err(format!("Embedded JSON exceeds its {byte_limit} byte budget."));
        }
    }
    if serde_json::to_vec(value)
        .map_err(|error| error.to_string())?
        .len()
        > byte_limit
    {
        return Err(format!("Embedded JSON exceeds its {byte_limit} byte budget."));
    }
    Ok(())
}
