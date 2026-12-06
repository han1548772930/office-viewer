//! OOXML date groups adapt to the existing date/logic predicate. No cell-value
//! snapshot or separate date-filter evaluator is introduced at the IO boundary.
use std::collections::BTreeSet;

use crate::{OfficeFilterNode, table_condition::{ConditionInfo, DateOperand, LogicJoin}};

const LEVELS: [&str; 6] = ["year", "month", "day", "hour", "minute", "second"];

#[derive(Clone, Copy, Debug, Eq, Ord, PartialEq, PartialOrd)]
struct DateGroup { level: usize, parts: [u32; 6] }

fn month_days(year: u32, month: u32, date1904: bool) -> u32 {
    match month { 2 if year == 1900 && !date1904 || year % 4 == 0 && (year % 100 != 0 || year % 400 == 0) => 29,
        2 => 28, 4 | 6 | 9 | 11 => 30, _ => 31 }
}
fn text(parts: [u32; 6]) -> String {
    format!("{:04}-{:02}-{:02}T{:02}:{:02}:{:02}", parts[0], parts[1], parts[2], parts[3], parts[4], parts[5])
}
impl DateGroup {
    fn read(node: &OfficeFilterNode, date1904: bool) -> Result<Self, String> {
        if !node.is_standard("dateGroupItem") || !node.children.is_empty() || !node.text.trim().is_empty()
            || node.attributes.keys().any(|key| key != "dateTimeGrouping" && !LEVELS.contains(&key.as_str())) {
            return Err("date-group extension needs its own Office adapter".into());
        }
        let grouping = node.attributes.get("dateTimeGrouping").ok_or("dateGroupItem is missing dateTimeGrouping")?;
        let level = LEVELS.iter().position(|value| *value == grouping.as_str()).ok_or("unsupported dateTimeGrouping")?;
        let mut parts = [1, 1, 1, 0, 0, 0];
        for (index, key) in LEVELS.iter().enumerate() {
            let value = node.attributes.get(*key);
            if index <= level && value.is_none() { return Err(format!("date group is missing {key}")); }
            if let Some(value) = value {
                let value = value.parse::<u32>().map_err(|_| format!("invalid date group {key}"))?;
                let valid = match index { 0 => (1..=9999).contains(&value), 1 => (1..=12).contains(&value),
                    2 => (1..=31).contains(&value), 3 => value < 24, _ => value < 60 };
                if !valid { return Err(format!("invalid date group {key}")); }
                if index <= level { parts[index] = value; }
            }
        }
        if parts[2] > month_days(parts[0], parts[1], date1904) { return Err("invalid date group calendar date".into()); }
        Ok(Self { level, parts })
    }
    fn next(self, date1904: bool) -> Option<[u32; 6]> {
        let mut parts = self.parts;
        parts[self.level] += 1;
        for index in (0..=self.level).rev() {
            let max = match index { 0 => 9999, 1 => 12, 2 => month_days(parts[0], parts[1], date1904), 3 => 23, _ => 59 };
            if parts[index] <= max { return Some(parts); }
            if index == 0 { return None; }
            parts[index] = if index <= 2 { 1 } else { 0 };
            parts[index - 1] += 1;
        }
        None
    }
    fn condition(self, date1904: bool) -> ConditionInfo {
        let lower = ConditionInfo::Date { compare_type: "afterOrEqual".into(), expected_value: Some(DateOperand::Text(text(self.parts))), anchor_time: None };
        // At year 9999 the storage-date evaluator already rejects serials past
        // the final supported calendar day. Do not invent an ISO year 10000.
        let Some(next) = self.next(date1904) else { return lower; };
        ConditionInfo::Logic { compare_type: LogicJoin::And, expected_value: vec![lower,
            ConditionInfo::Date { compare_type: "before".into(), expected_value: Some(DateOperand::Text(text(next))), anchor_time: None }] }
    }
    fn xml(self) -> String {
        let mut result = format!("<dateGroupItem dateTimeGrouping=\"{}\"", LEVELS[self.level]);
        for (index, field) in LEVELS.iter().enumerate().take(self.level + 1) { result.push_str(&format!(" {field}=\"{}\"", self.parts[index])); }
        result.push_str("/>"); result
    }
}

fn join(mut conditions: Vec<ConditionInfo>) -> ConditionInfo {
    while conditions.len() > 16 {
        conditions = conditions.chunks(16).map(|children| if children.len() == 1 { children[0].clone() }
            else { ConditionInfo::Logic { compare_type: LogicJoin::Or, expected_value: children.to_vec() } }).collect();
    }
    if conditions.len() == 1 { conditions.pop().unwrap() } else { ConditionInfo::Logic { compare_type: LogicJoin::Or, expected_value: conditions } }
}

/// Pure Gregorian groups are projected as bounded ISO intervals. Mixed scalar
/// or blank unions and other calendar types retain their complete source until
/// their own predicate model is available; callers never publish a partial OR.
pub fn read_filter(node: &OfficeFilterNode, date1904: bool) -> Result<ConditionInfo, String> {
    if !node.is_standard("filters") || !node.text.trim().is_empty() || node.children.is_empty()
        || node.attributes.keys().any(|key| !matches!(key.as_str(), "calendarType" | "blank")) {
        return Err("invalid or extended date-group filter".into());
    }
    if node.attributes.get("calendarType").is_some_and(|calendar| calendar != "gregorian") {
        return Err("non-Gregorian date groups need their own calendar adapter".into());
    }
    if node.attributes.get("blank").is_some_and(|value| !matches!(value.as_str(), "0" | "false")) {
        return Err("date groups combined with blank members need a union predicate adapter".into());
    }
    let mut groups = BTreeSet::new();
    for child in &node.children {
        groups.insert(DateGroup::read(child, date1904)?);
        if groups.len() > 128 { return Err("date-group expression exceeds the typed condition budget".into()); }
    }
    let result = join(groups.into_iter().map(|group| group.condition(date1904)).collect());
    result.validate()?;
    Ok(result)
}

fn from_date_text(value: &str) -> Option<[u32; 6]> {
    if value.len() != 19 || value.as_bytes()[10] != b'T' || value.as_bytes()[13] != b':' || value.as_bytes()[16] != b':' { return None; }
    let bytes = value.as_bytes();
    let number = |start, end| std::str::from_utf8(&bytes[start..end]).ok()?.parse::<u32>().ok();
    Some([number(0, 4)?, number(5, 7)?, number(8, 10)?, number(11, 13)?, number(14, 16)?, number(17, 19)?])
}
fn date_operand(info: &ConditionInfo, operator: &str) -> Option<[u32; 6]> {
    match info { ConditionInfo::Date { compare_type, expected_value: Some(DateOperand::Text(value)), anchor_time: None }
        if compare_type == operator => from_date_text(value), _ => None }
}
fn group_from_condition(info: &ConditionInfo, date1904: bool) -> Option<DateGroup> {
    let (lower, upper) = match info {
        ConditionInfo::Logic { compare_type: LogicJoin::And, expected_value } if expected_value.len() == 2 =>
            (date_operand(&expected_value[0], "afterOrEqual")?, Some(date_operand(&expected_value[1], "before")?)),
        _ => (date_operand(info, "afterOrEqual")?, None),
    };
    // Prefer the largest exact period; no fuzzy float equality or native cache
    // threshold is used to infer calendar group identity.
    for level in 0..6 {
        if ((level + 1)..6).any(|index| lower[index] != if index <= 2 { 1 } else { 0 }) { continue; }
        let group = DateGroup { level, parts: lower };
        if group.parts[2] <= month_days(group.parts[0], group.parts[1], date1904) && group.next(date1904) == upper { return Some(group); }
    }
    None
}
fn collect(info: &ConditionInfo, date1904: bool, groups: &mut BTreeSet<DateGroup>) -> Option<()> {
    if let Some(group) = group_from_condition(info, date1904) { groups.insert(group); return Some(()); }
    if let ConditionInfo::Logic { compare_type: LogicJoin::Or, expected_value } = info {
        for child in expected_value { collect(child, date1904, groups)?; }
        Some(())
    } else { None }
}
/// Reverse only exact interval shapes into native groups. Other author logic
/// continues through the ordinary custom/dynamic/snapshot writer.
pub fn write_filter(info: &ConditionInfo, date1904: bool) -> Option<String> {
    info.validate().ok()?;
    let mut groups = BTreeSet::new(); collect(info, date1904, &mut groups)?;
    if groups.is_empty() { return None; }
    Some(format!("<filters calendarType=\"gregorian\">{}</filters>", groups.into_iter().map(DateGroup::xml).collect::<String>()))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::conditional_format_xml;
    use serde_json::{Value, json};
    fn node(xml: &str) -> OfficeFilterNode {
        OfficeFilterNode::from_element(&conditional_format_xml::parse(&xml.replacen("<filters", &format!("<filters xmlns=\"{}\"", conditional_format_xml::MAIN_NAMESPACE), 1)).unwrap())
    }
    fn encode(xml: &str, date1904: bool) -> Value { serde_json::to_value(read_filter(&node(xml), date1904).unwrap()).unwrap() }

    #[test]
    fn each_group_level_is_a_half_open_calendar_interval_and_reexports_native_groups() {
        for (attrs, lower, upper) in [
            ("dateTimeGrouping=\"year\" year=\"2026\"", "2026-01-01T00:00:00", "2027-01-01T00:00:00"),
            ("dateTimeGrouping=\"month\" year=\"2024\" month=\"2\"", "2024-02-01T00:00:00", "2024-03-01T00:00:00"),
            ("dateTimeGrouping=\"day\" year=\"2024\" month=\"2\" day=\"29\"", "2024-02-29T00:00:00", "2024-03-01T00:00:00"),
            ("dateTimeGrouping=\"hour\" year=\"2026\" month=\"12\" day=\"31\" hour=\"23\"", "2026-12-31T23:00:00", "2027-01-01T00:00:00"),
            ("dateTimeGrouping=\"minute\" year=\"2026\" month=\"12\" day=\"31\" hour=\"23\" minute=\"59\"", "2026-12-31T23:59:00", "2027-01-01T00:00:00"),
            ("dateTimeGrouping=\"second\" year=\"2026\" month=\"12\" day=\"31\" hour=\"23\" minute=\"59\" second=\"59\"", "2026-12-31T23:59:59", "2027-01-01T00:00:00"),
        ] {
            let xml = format!("<filters><dateGroupItem {attrs}/></filters>");
            let info = read_filter(&node(&xml), false).unwrap(); let value = serde_json::to_value(&info).unwrap();
            assert_eq!(value["expectedValue"][0]["expectedValue"], lower);
            assert_eq!(value["expectedValue"][1]["expectedValue"], upper);
            assert_eq!(value["expectedValue"][1]["compareType"], "before");
            assert_eq!(encode(&write_filter(&info, false).unwrap(), false), value);
        }
    }
    #[test]
    fn the_two_workbook_calendars_handle_the_1900_fiction_without_accepting_it_as_a_1904_date() {
        let xml = "<filters><dateGroupItem dateTimeGrouping=\"day\" year=\"1900\" month=\"2\" day=\"28\"/></filters>";
        assert_eq!(encode(xml, false)["expectedValue"][1]["expectedValue"], "1900-02-29T00:00:00");
        assert_eq!(encode(xml, true)["expectedValue"][1]["expectedValue"], "1900-03-01T00:00:00");
        let fictitious = xml.replace("day=\"28\"", "day=\"29\"");
        assert!(read_filter(&node(&fictitious), true).is_err());
        assert_eq!(encode(&fictitious, false)["expectedValue"][1]["expectedValue"], "1900-03-01T00:00:00");
    }
    #[test]
    fn groups_form_a_bounded_or_tree_and_duplicates_do_not_consume_extra_predicate_nodes() {
        let children = (2000..2040).map(|year| format!("<dateGroupItem dateTimeGrouping=\"year\" year=\"{year}\"/>")).collect::<String>();
        let xml = format!("<filters>{children}{children}</filters>");
        let info = read_filter(&node(&xml), false).unwrap(); info.validate().unwrap();
        let native = write_filter(&info, false).unwrap(); assert_eq!(native.matches("<dateGroupItem ").count(), 40);
        let oversized = format!("<filters>{children}<dateGroupItem dateTimeGrouping=\"year\" year=\"2040\"/><dateGroupItem dateTimeGrouping=\"year\" year=\"2041\"/></filters>");
        assert!(read_filter(&node(&oversized), false).is_err());
    }
    #[test]
    fn mixed_extended_non_gregorian_or_invalid_groups_are_never_partially_projected() {
        for xml in [
            "<filters blank=\"1\"><dateGroupItem dateTimeGrouping=\"year\" year=\"2026\"/></filters>",
            "<filters calendarType=\"hijri\"><dateGroupItem dateTimeGrouping=\"year\" year=\"1448\"/></filters>",
            "<filters><dateGroupItem dateTimeGrouping=\"year\" year=\"2026\"/><filter val=\"text\"/></filters>",
            "<filters><dateGroupItem dateTimeGrouping=\"month\" year=\"2026\"/></filters>",
            "<filters><dateGroupItem dateTimeGrouping=\"day\" year=\"2025\" month=\"2\" day=\"29\"/></filters>",
            "<filters><dateGroupItem dateTimeGrouping=\"hour\" year=\"2026\" month=\"1\" day=\"1\" hour=\"24\"/></filters>",
        ] { assert!(read_filter(&node(xml), false).is_err(), "{xml}"); }
    }
    #[test]
    fn final_supported_year_does_not_invent_year_10000_and_nonexact_author_logic_stays_ordinary() {
        let xml = "<filters><dateGroupItem dateTimeGrouping=\"year\" year=\"9999\"/></filters>";
        let info = read_filter(&node(xml), false).unwrap();
        assert_eq!(serde_json::to_value(&info).unwrap(), json!({ "conditionType": "date", "compareType": "afterOrEqual", "expectedValue": "9999-01-01T00:00:00" }));
        assert_eq!(encode(&write_filter(&info, false).unwrap(), false), serde_json::to_value(info).unwrap());
        let ordinary: ConditionInfo = serde_json::from_value(json!({ "conditionType": "logic", "compareType": "and", "expectedValue": [
            { "conditionType": "date", "compareType": "afterOrEqual", "expectedValue": "2026-01-01T00:00:00" },
            { "conditionType": "date", "compareType": "before", "expectedValue": "2026-01-02T12:00:00" }
        ] })).unwrap();
        assert!(write_filter(&ordinary, false).is_none());
    }
}
