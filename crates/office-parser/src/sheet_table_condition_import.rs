//! Native dynamic definitions stay dynamic after import. Cached thresholds are
//! visibility evidence, never substituted for the authored rule definition.
use office_io_common::{OfficeFilterNode, table_condition::{ConditionInfo, NumberOperand, period_date, relative_date}};
use super::FilterCriterion;

pub(super) fn read(node: &OfficeFilterNode) -> Result<FilterCriterion, String> {
    if !node.children.is_empty() { return Err("extended native dynamic filter requires its own adapter".into()); }
    let number = |name: &str| -> Result<Option<f64>, String> {
        node.attributes.get(name).map(|value| value.parse::<f64>().ok().filter(|value| value.is_finite()).ok_or_else(|| format!("invalid dynamic filter {name}"))).transpose()
    };
    let info = if node.is_standard("dynamicFilter") {
        number("val")?; number("maxVal")?;
        let kind = node.attributes.get("type").ok_or("dynamicFilter is missing type")?;
        if matches!(kind.as_str(), "aboveAverage" | "belowAverage") {
            ConditionInfo::Number { compare_type: if kind == "aboveAverage" { "above" } else { "below" }.into(), expected_value: None }
        } else {
            let compare = if kind.starts_with('M') || kind.starts_with('Q') { kind.to_lowercase() } else { kind.clone() };
            if !relative_date(&compare) && !period_date(&compare) { return Err(format!("dynamicFilter {kind} requires a separate condition adapter")); }
            ConditionInfo::Date { compare_type: compare, expected_value: None, anchor_time: None }
        }
    } else if node.is_standard("top10") {
        let flag = |name: &str, default: bool| -> Result<bool, String> { match node.attributes.get(name).map(String::as_str) {
            None => Ok(default), Some("1" | "true") => Ok(true), Some("0" | "false") => Ok(false), _ => Err(format!("invalid top10 {name}")),
        } };
        number("filterVal")?;
        let count = number("val")?.ok_or("top10 is missing val")?;
        let compare_type = match (flag("top", true)?, flag("percent", false)?) {
            (true, false) => "topN",
            (false, false) => "bottomN",
            (true, true) => "topPercent",
            (false, true) => "bottomPercent",
        };
        ConditionInfo::Number { compare_type: compare_type.into(), expected_value: Some(NumberOperand::Number(count)) }
    } else { return Err("not a standard dynamic/table filter".into()); };
    info.validate()?;
    Ok(FilterCriterion::TableCondition { filter_info: info })
}
