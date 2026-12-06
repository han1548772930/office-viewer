//! Persisted table conditions shared by the parser and writer. Evaluation is
//! owned by the application predicate; this module validates control data only.
use serde::{Deserialize, Deserializer, Serialize};

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(untagged)]
pub enum NumberOperand { Number(f64), Range([f64; 2]) }
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(untagged)]
pub enum DateOperand { Text(String), Range([String; 2]) }
#[derive(Debug, Clone, Copy, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum LogicJoin { And, Or }

fn present<'de, D: Deserializer<'de>, T: Deserialize<'de>>(deserializer: D) -> Result<Option<T>, D::Error> {
    T::deserialize(deserializer).map(Some)
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(tag = "conditionType", rename_all = "camelCase", deny_unknown_fields)]
pub enum ConditionInfo {
    String { #[serde(rename = "compareType")] compare_type: String, #[serde(rename = "expectedValue")] expected_value: String },
    Number { #[serde(rename = "compareType")] compare_type: String,
        #[serde(default, rename = "expectedValue", skip_serializing_if = "Option::is_none", deserialize_with = "present")] expected_value: Option<NumberOperand> },
    Date { #[serde(rename = "compareType")] compare_type: String,
        #[serde(default, rename = "expectedValue", skip_serializing_if = "Option::is_none", deserialize_with = "present")] expected_value: Option<DateOperand>,
        #[serde(default, rename = "anchorTime", skip_serializing_if = "Option::is_none", deserialize_with = "present")] anchor_time: Option<f64> },
    Logic { #[serde(rename = "compareType")] compare_type: LogicJoin, #[serde(rename = "expectedValue")] expected_value: Vec<ConditionInfo> },
}

pub fn relative_date(compare: &str) -> bool {
    matches!(compare, "today" | "yesterday" | "tomorrow" | "thisWeek" | "lastWeek" | "nextWeek" | "thisMonth" | "lastMonth" | "nextMonth"
        | "thisQuarter" | "lastQuarter" | "nextQuarter" | "thisYear" | "lastYear" | "nextYear" | "yearToDate")
}
pub fn period_date(compare: &str) -> bool { matches!(compare, "m1" | "m2" | "m3" | "m4" | "m5" | "m6" | "m7" | "m8" | "m9" | "m10" | "m11" | "m12" | "q1" | "q2" | "q3" | "q4") }
fn iso(value: &str) -> bool {
    let bytes = value.as_bytes();
    if value.len() < 10 || bytes.get(4) != Some(&b'-') || bytes.get(7) != Some(&b'-')
        || value.len() > 10 && bytes.get(10) != Some(&b'T') { return false; }
    // Excel's two synthetic dates are wall-calendar values, not UTC instants.
    // Keep the canonical boundary identical to the application normalizer.
    if (value.starts_with("1900-01-00") || value.starts_with("1900-02-29"))
        && bytes[10..].iter().any(|byte| matches!(*byte, b'Z' | b'+' | b'-')) { return false; }
    crate::excel_date::condition_date_serial(value, false).is_some()
}

impl ConditionInfo {
    pub fn validate(&self) -> Result<(), String> {
        let mut nodes = 0;
        self.validate_at(0, &mut nodes)
    }
    fn validate_at(&self, depth: usize, nodes: &mut usize) -> Result<(), String> {
        *nodes += 1;
        if depth > 8 || *nodes > 128 { return Err("TABLE_CONDITION_LIMIT: logic exceeds 8 levels or 128 nodes".into()); }
        match self {
            Self::String { compare_type, .. } if !matches!(compare_type.as_str(), "equal" | "notEqual" | "contains" | "notContains" | "startsWith" | "notStartsWith" | "endsWith" | "notEndsWith") => return Err("TABLE_CONDITION_INVALID: unknown string comparator".into()),
            Self::String { expected_value, .. } if expected_value.len() > 1_048_576 => return Err("TABLE_CONDITION_LIMIT: text operand exceeds 1 MiB".into()),
            Self::Number { compare_type, expected_value } => {
                let pair = matches!(compare_type.as_str(), "between" | "notBetween");
                if matches!(compare_type.as_str(), "above" | "below") {
                    if expected_value.is_some() { return Err("TABLE_CONDITION_INVALID: average conditions do not take an operand".into()); }
                } else {
                    let finite = match expected_value { Some(NumberOperand::Number(value)) => value.is_finite() && !pair,
                        Some(NumberOperand::Range(values)) => pair && values.iter().all(|value| value.is_finite()), None => false };
                    let rank = matches!(compare_type.as_str(), "topN" | "bottomN" | "topPercent" | "bottomPercent");
                    if !finite || !rank && !matches!(compare_type.as_str(), "equal" | "notEqual" | "greaterThan" | "greaterThanOrEqual" | "lessThan" | "lessThanOrEqual" | "between" | "notBetween") {
                        return Err("TABLE_CONDITION_INVALID: invalid number comparator or operand".into());
                    }
                    let rank_maximum = if compare_type.ends_with("Percent") { 100.0 } else { 1_048_576.0 };
                    if rank && !matches!(expected_value, Some(NumberOperand::Number(value)) if *value >= 1.0 && *value <= rank_maximum && value.fract() == 0.0) {
                        return Err("TABLE_CONDITION_INVALID: rank needs a bounded positive integer".into());
                    }
                }
            }
            Self::Date { compare_type, expected_value, anchor_time } => {
                if anchor_time.is_some_and(|value| !value.is_finite() || value.abs() > 8.64e15) { return Err("TABLE_CONDITION_INVALID: invalid date anchor".into()); }
                if relative_date(compare_type) || period_date(compare_type) {
                    if expected_value.is_some() { return Err("TABLE_CONDITION_INVALID: relative/period date does not take an operand".into()); }
                } else {
                    let pair = matches!(compare_type.as_str(), "between" | "notBetween");
                    let valid = match expected_value { Some(DateOperand::Text(value)) => !pair && iso(value), Some(DateOperand::Range(values)) => pair && values.iter().all(|value| iso(value)), None => false };
                    if !valid || !matches!(compare_type.as_str(), "equal" | "notEqual" | "after" | "afterOrEqual" | "before" | "beforeOrEqual" | "between" | "notBetween") {
                        return Err("TABLE_CONDITION_INVALID: invalid ISO date comparator or operand".into());
                    }
                }
            }
            Self::Logic { expected_value, .. } => {
                if !(2..=16).contains(&expected_value.len()) { return Err("TABLE_CONDITION_INVALID: logic needs 2..16 child conditions".into()); }
                for child in expected_value { child.validate_at(depth + 1, nodes)?; }
            }
            _ => {}
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;
    #[test]
    fn nested_conditions_keep_definitions_anchors_and_early_iso_thresholds() {
        let input = json!({ "conditionType": "logic", "compareType": "and", "expectedValue": [
            { "conditionType": "date", "compareType": "today", "anchorTime": 0.0 },
            { "conditionType": "date", "compareType": "after", "expectedValue": "0001-01-01" },
            { "conditionType": "number", "compareType": "topN", "expectedValue": 3.0 }
        ] });
        let value: ConditionInfo = serde_json::from_value(input.clone()).unwrap(); value.validate().unwrap();
        assert_eq!(serde_json::to_value(value).unwrap(), input);
    }
    #[test]
    fn bad_operands_ambiguous_logic_and_unbounded_aggregation_are_rejected() {
        for input in [
            json!({ "conditionType": "logic", "compareType": "equal", "expectedValue": [] }),
            json!({ "conditionType": "logic", "compareType": "and", "expectedValue": [] }),
            json!({ "conditionType": "number", "compareType": "topN", "expectedValue": 0 }),
            json!({ "conditionType": "number", "compareType": "topN", "expectedValue": 1.5 }),
            json!({ "conditionType": "number", "compareType": "between", "expectedValue": 1 }),
            json!({ "conditionType": "number", "compareType": "above", "expectedValue": 1 }),
            json!({ "conditionType": "date", "compareType": "equal", "expectedValue": "2025-02-29" }),
            json!({ "conditionType": "date", "compareType": "equal", "expectedValue": "2026-11-29 12:00:00" }),
            json!({ "conditionType": "date", "compareType": "equal", "expectedValue": "1900-02-29T12:00:00Z" }),
            json!({ "conditionType": "date", "compareType": "equal", "expectedValue": "1900-01-00T12:00:00+01:00" }),
            json!({ "conditionType": "date", "compareType": "m01" }),
        ] {
            assert!(serde_json::from_value::<ConditionInfo>(input).map_or(true, |info| info.validate().is_err()));
        }
    }
}
