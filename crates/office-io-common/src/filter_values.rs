//! Persistent raw/typed member identities shared by worksheet and table IO.
//! This is a control DTO; row filtering remains owned by the application engine.
use serde::{Deserialize, Deserializer, Serialize};
use serde_json::Value;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SelectionMode { Include, Exclude }
#[derive(Debug, Clone, Copy, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum MemberComparison { TableText }

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(tag = "type", rename_all = "camelCase", deny_unknown_fields)]
pub enum RecordValue {
    Blank {},
    String { value: String },
    Number { value: f64 },
    Date { value: f64 },
    Boolean { value: bool },
    Error { value: String },
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(untagged)]
pub enum RecordMember { Typed(RecordValue), Scalar(Value) }

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(tag = "mode", rename_all = "camelCase", deny_unknown_fields)]
pub enum RecordSelection {
    All {},
    Include { values: Vec<RecordMember> },
    Exclude { values: Vec<RecordMember> },
}

fn present<'de, D: Deserializer<'de>, T: Deserialize<'de>>(deserializer: D) -> Result<Option<T>, D::Error> {
    T::deserialize(deserializer).map(Some)
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ValueFilter {
    pub selected_items: Vec<Value>,
    #[serde(default, skip_serializing_if = "Option::is_none", deserialize_with = "present")]
    pub comparison: Option<MemberComparison>,
    #[serde(default, skip_serializing_if = "Option::is_none", deserialize_with = "present")]
    pub selection_mode: Option<SelectionMode>,
    #[serde(default, skip_serializing_if = "Option::is_none", deserialize_with = "present")]
    pub record_selection: Option<RecordSelection>,
    #[serde(default, skip_serializing_if = "Option::is_none", deserialize_with = "present")]
    pub record_date1904: Option<bool>,
}

pub fn scalar(value: &Value) -> bool { value.is_null() || value.is_string() || value.is_boolean()
    || value.as_f64().is_some_and(f64::is_finite) }

impl ValueFilter {
    pub fn include(selected_items: Vec<Value>) -> Self {
        Self { selected_items, comparison: None, selection_mode: None, record_selection: None, record_date1904: None }
    }
    pub fn validate(&self) -> Result<(), String> {
        if self.selected_items.iter().any(|value| !scalar(value)) { return Err("AutoFilter members must be finite scalar values".into()); }
        if self.comparison.is_some() && self.selected_items.iter().any(|value| !value.is_string()) { return Err("table manual member keys must be strings".into()); }
        if self.comparison.is_some() && self.record_selection.is_some() { return Err("table manual text comparison cannot be combined with typed record selection".into()); }
        let values = match &self.record_selection {
            None | Some(RecordSelection::All {}) => return Ok(()),
            Some(RecordSelection::Include { values } | RecordSelection::Exclude { values }) => values,
        };
        for member in values {
            match member {
                RecordMember::Scalar(value) if !scalar(value) => return Err("AutoFilter record members must be finite scalars or valid typed records".into()),
                RecordMember::Typed(RecordValue::Number { value } | RecordValue::Date { value }) if !value.is_finite() => return Err("AutoFilter record numeric values must be finite".into()),
                _ => {}
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn member_selection_keeps_calendar_error_date_and_raw_type_identities() {
        let input = json!({ "selectedItems": [1, "1", true, null], "selectionMode": "exclude", "recordDate1904": false,
            "recordSelection": { "mode": "include", "values": [1, { "type": "number", "value": 1.5 },
                { "type": "date", "value": 1.5 }, { "type": "blank" }, { "type": "error", "value": "#N/A" }] } });
        let parsed: ValueFilter = serde_json::from_value(input.clone()).unwrap(); parsed.validate().unwrap();
        assert_eq!(serde_json::to_value(parsed).unwrap(), input);
    }

    #[test]
    fn malformed_member_modes_null_fields_and_typed_values_are_rejected() {
        for input in [
            json!({ "selectedItems": [], "selectionMode": "xor" }), json!({ "selectedItems": [], "recordDate1904": null }),
            json!({ "selectedItems": [], "recordSelection": { "mode": "all", "values": [] } }),
            json!({ "selectedItems": [], "recordSelection": { "mode": "include", "values": [{ "type": "blank", "value": null }] } }),
            json!({ "selectedItems": [], "recordSelection": { "mode": "exclude", "values": [{ "type": "date", "value": "1" }] } }),
            json!({ "selectedItems": [{}] }),
            json!({ "selectedItems": [1], "comparison": "tableText" }), json!({ "selectedItems": [], "comparison": "locale" }),
            json!({ "selectedItems": [], "comparison": "tableText", "recordSelection": { "mode": "all" } }),
        ] {
            let invalid = match serde_json::from_value::<ValueFilter>(input) { Ok(filter) => filter.validate().is_err(), Err(_) => true };
            assert!(invalid);
        }
    }
}
