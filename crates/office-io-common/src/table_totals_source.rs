//! Current authored footer cells retained while the physical totals row is hidden.
use serde::{Deserialize, Serialize};
use serde_json::{Map, Value, json};
use std::collections::BTreeMap;
use crate::{conditional_format_xml::Element, sheet_table_source as native, table_view::{PublicColumnDataType, PublicColumnSource}};

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TotalsCellSource {
    pub cell: Map<String, Value>,
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    pub styles: BTreeMap<String, Map<String, Value>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub column_formula: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub formula_is_array: Option<bool>,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TotalsRowSource { pub version: u8, pub columns: BTreeMap<String, TotalsCellSource> }

/// Count serialized bytes without allocating an entire footer-sized buffer.
/// Individual cell limits are checked separately; many legal cells must still
/// fit the same aggregate budget used by the TypeScript adoption boundary.
pub fn validate_footer_bytes<T: Serialize + ?Sized>(value: &T) -> Result<(), String> {
    struct Budget(usize);
    impl std::io::Write for Budget {
        fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
            self.0 = self.0.saturating_add(bytes.len());
            if self.0 > 16 * 1024 * 1024 { return Err(std::io::Error::other("hidden footer exceeds 16 MiB")); }
            Ok(bytes.len())
        }
        fn flush(&mut self) -> std::io::Result<()> { Ok(()) }
    }
    serde_json::to_writer(Budget(0), value).map_err(|error| format!("TABLE_TOTALS_SOURCE_LIMIT: {error}"))
}

impl TotalsCellSource {
    pub fn validate(&self, root: &Element, column: &Element, index: usize) -> Result<(), String> {
        let fail = || "TABLE_TOTALS_SOURCE_INVALID: hidden footer ownership or formula baseline does not match current table".to_owned();
        let range = root.attrs.get("ref").and_then(|value| native::range(value)).ok_or_else(fail)?;
        if root.attrs.get("totalsRowCount").is_some_and(|value| value != "0") || range[2] >= 1_048_575 { return Err(fail()); }
        let row = range[2] + 1; let col = range[1] + index as u32;
        if self.cell.get("row").and_then(Value::as_u64) != Some(u64::from(row)) || self.cell.get("col").and_then(Value::as_u64) != Some(u64::from(col))
            || self.cell.get("id").and_then(Value::as_str) != Some(format!("{row}:{col}").as_str()) || !self.cell.get("style").is_some_and(Value::is_object)
            || !self.cell.get("display").is_some_and(Value::is_string) { return Err(fail()); }
        let cell_formula = match self.cell.get("formula") { Some(Value::Null) => None, Some(Value::String(value)) => Some(value.as_str()), _ => return Err(fail()) };
        let explicit = column.child("totalsRowFormula").map(|node| format!("={}", node.text.trim_start_matches('=')));
        let subtotal = match column.attribute_ns("", "totalsRowFunction") {
            Some("average") => Some(101), Some("countNums") => Some(102), Some("count") => Some(103), Some("max") => Some(104),
            Some("min") => Some(105), Some("stdDev") => Some(107), Some("sum") => Some(109), Some("var") => Some(110), _ => None,
        };
        let expected = explicit.or_else(|| subtotal.and_then(|code| {
            let name = root.attribute_ns("", "displayName").or_else(|| root.attribute_ns("", "name"))?;
            let caption = column.attribute_ns("", "name")?;
            let mut escaped = String::new(); for character in caption.chars() { if matches!(character, '[' | ']' | '#' | '@' | '\'') { escaped.push('\''); } escaped.push(character); }
            Some(format!("=SUBTOTAL({code},{name}[{escaped}])"))
        }));
        if self.column_formula.as_deref() != expected.as_deref() || cell_formula != self.column_formula.as_deref()
            || self.formula_is_array.unwrap_or(false) != column.child("totalsRowFormula").map(|node| native::flag(node, "array")).transpose()?.flatten().unwrap_or(false) { return Err(fail()); }
        let marker = self.cell.get("metadata").and_then(|metadata| metadata.get("nativeFormula"));
        let current_array = marker.is_some_and(|marker| marker.get("type").and_then(Value::as_str) == Some("array") && marker.get("formula").and_then(Value::as_str) == cell_formula);
        if current_array != self.formula_is_array.unwrap_or(false) { return Err(fail()); }
        let value = self.cell.get("value").ok_or_else(fail)?;
        if !value.is_null() && !value.is_boolean() && !value.is_string() && !value.is_number() { return Err(fail()); }
        let references = [self.cell.get("authoredStyleReference").and_then(Value::as_str), self.cell.get("themeStyle").and_then(Value::as_str)];
        if self.styles.len() > 2 || references.iter().flatten().any(|reference| !self.styles.contains_key(*reference))
            || self.styles.keys().any(|reference| !references.contains(&Some(reference.as_str()))) { return Err("TABLE_TOTALS_SOURCE_INVALID: missing or unrelated named-style dependencies".into()); }
        let source = serde_json::to_value(self).map_err(|error| error.to_string())?;
        PublicColumnSource { data_type: PublicColumnDataType::None, meta: serde_json::from_value(json!({"source":source})).map_err(|error| error.to_string())?, style: Map::new() }.validate()
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    fn root() -> Element { crate::conditional_format_xml::parse(&format!("<table xmlns=\"{}\" name=\"Orders\" ref=\"A1:B4\" totalsRowCount=\"0\"><tableColumns><tableColumn id=\"1\" name=\"Item\"/><tableColumn id=\"2\" name=\"Amount\" totalsRowFunction=\"custom\"><totalsRowFormula array=\"1\">SUM(Orders[Amount])</totalsRowFormula></tableColumn></tableColumns></table>",crate::conditional_format_xml::MAIN_NAMESPACE)).unwrap() }
    fn source() -> TotalsCellSource { serde_json::from_value(json!({"columnFormula":"=SUM(Orders[Amount])","formulaIsArray":true,"styles":{"Named":{"font":{"bold":false}}},
        "cell":{"id":"4:1","row":4,"col":1,"formula":"=SUM(Orders[Amount])","value":0,"display":"0","style":{},"authoredStyleReference":"Named","metadata":{"nativeFormula":{"type":"array","formula":"=SUM(Orders[Amount])"}}}})).unwrap() }
    #[test]
    fn hidden_cell_validation_binds_current_formula_geometry_array_intent_and_exact_style_dependencies() {
        let root = root(); let column = native::columns(&root).unwrap()[1]; let mut source = source(); source.validate(&root, column, 1).unwrap();
        source.column_formula = Some("=Old()".into()); assert!(source.validate(&root, column, 1).is_err());
        source = self::source(); source.formula_is_array = Some(false); assert!(source.validate(&root, column, 1).is_err());
        source = self::source(); source.styles.clear(); assert!(source.validate(&root, column, 1).is_err());
        source = self::source(); source.cell.insert("row".into(), json!(3)); assert!(source.validate(&root, column, 1).is_err());
    }
    #[test]
    fn hidden_cell_limits_and_unknown_fields_are_not_silently_removed_during_json_adoption() {
        let root = root(); let column = native::columns(&root).unwrap()[1]; let mut source = source();
        source.cell.insert("metadata".into(), json!({"text":"x".repeat(1024 * 1024)})); assert!(source.validate(&root, column, 1).is_err());
        let mut value = serde_json::to_value(self::source()).unwrap(); value["unexpected"] = json!(true);
        assert!(serde_json::from_value::<TotalsCellSource>(value).is_err());
    }
    #[test]
    fn many_individually_admissible_footer_cells_share_one_aggregate_byte_budget() {
        let mut source = source(); source.cell.insert("display".into(), json!("x".repeat(900_000)));
        source.validate(&root(), native::columns(&root()).unwrap()[1], 1).unwrap();
        let small = (0..16).map(|index| (format!("stable-{index}"), &source)).collect::<BTreeMap<_, _>>();
        validate_footer_bytes(&small).unwrap();
        let large = (0..20).map(|index| (format!("stable-{index}"), &source)).collect::<BTreeMap<_, _>>();
        assert!(validate_footer_bytes(&large).unwrap_err().starts_with("TABLE_TOTALS_SOURCE_LIMIT:"));
    }
}
