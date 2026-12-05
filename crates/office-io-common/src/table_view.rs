//! Table control state is separate from the native editable table source.
use serde::{Deserialize, Serialize};
use crate::{conditional_format_xml::Element, sheet_table_source as source, OfficeFilterNode};

pub const NAMESPACE: &str = "urn:office-studio:table-view:1";
pub const EXTENSION_URI: &str = "{6579EFD4-DAD0-432A-AD0D-533EEA08C5D8}";

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ColumnView {
    pub office_column_id: u32, pub show_filter_button: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub public_source: Option<PublicColumnSource>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub totals_cell_source: Option<crate::table_totals_source::TotalsCellSource>,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PublicColumnSource {
    pub data_type: PublicColumnDataType,
    pub meta: serde_json::Map<String, serde_json::Value>,
    pub style: serde_json::Map<String, serde_json::Value>,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum PublicColumnDataType { None, String, Number, Date, Bool, Checkbox, List }

impl PublicColumnSource {
    pub fn validate(&self) -> Result<(), String> {
        let mut work = 0usize;
        fn visit(value: &serde_json::Value, depth: usize, work: &mut usize) -> Result<(), String> {
            *work += 1;
            if depth > 32 || *work > 100_000 { return Err("TABLE_VIEW_LIMIT: public column JSON exceeds depth or node budget".into()); }
            match value {
                serde_json::Value::Object(values) => for value in values.values() { visit(value, depth + 1, work)?; },
                serde_json::Value::Array(values) => for value in values { visit(value, depth + 1, work)?; },
                _ => {},
            }
            Ok(())
        }
        for value in self.meta.values().chain(self.style.values()) { visit(value, 0, &mut work)?; }
        let bytes = serde_json::to_vec(self).map_err(|error| error.to_string())?;
        if bytes.len() > 1024 * 1024 { return Err("TABLE_VIEW_LIMIT: public column JSON exceeds byte budget".into()); }
        Ok(())
    }
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SortCriterion {
    pub office_column_id: u32,
    pub direction: SortDirection,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub by: Option<crate::sheet_sort_state::SortPredicate>,
}
#[derive(Debug, Clone, Copy, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SortDirection { Ascending, Descending }
pub fn deserialize_meta<'de, D: serde::Deserializer<'de>>(deserializer: D) -> Result<Option<serde_json::Map<String, serde_json::Value>>, D::Error> {
    serde_json::Map::<String, serde_json::Value>::deserialize(deserializer).map(Some)
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SortInfo { pub criteria: Vec<SortCriterion>, pub locale: Option<String> }
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TableViewState {
    pub show_auto_filter: Option<bool>, pub columns: Vec<ColumnView>, pub sort_info: Option<SortInfo>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub theme: Option<crate::table_theme::ThemeState>,
    #[serde(default, deserialize_with = "deserialize_meta", skip_serializing_if = "Option::is_none")]
    pub meta: Option<serde_json::Map<String, serde_json::Value>>,
}

pub fn fingerprint(root: &Element) -> Result<String, String> {
    let mut node = OfficeFilterNode::from_element(root);
    fn structural_space(node: &mut OfficeFilterNode) {
        if node.text.trim().is_empty() { node.text.clear(); }
        for child in &mut node.children { structural_space(child); }
    }
    structural_space(&mut node);
    node.attributes.retain(|name, _| matches!(name.as_str(), "id" | "ref" | "headerRowCount" | "totalsRowCount"));
    node.children.retain(|child| child.is_standard("autoFilter") || child.is_standard("sortState") || child.is_standard("tableColumns"));
    for columns in node.children.iter_mut().filter(|child| child.is_standard("tableColumns")) {
        columns.attributes.clear(); columns.text.clear();
        columns.children.retain(|child| child.is_standard("tableColumn"));
        for column in &mut columns.children { column.attributes.retain(|name, _| name == "id"); column.children.clear(); column.text.clear(); }
    }
    crate::office_filter_fingerprint(Some(&node), |_| Ok(None))
}

pub fn validate(state: &TableViewState, root: &Element) -> Result<(), String> {
    if let Some(meta) = &state.meta {
        PublicColumnSource { data_type: PublicColumnDataType::None, meta: meta.clone(), style: serde_json::Map::new() }.validate()?;
    }
    if let Some(theme) = &state.theme { theme.validate()?; }
    if let Some(theme) = &state.theme {
        let range = root.attrs.get("ref").and_then(|reference| source::range(reference)).ok_or("TABLE_THEME_INVALID: invalid proof table range")?;
        let mut cells = std::collections::BTreeSet::new();
        if theme.cell_styles.iter().any(|proof| proof.row != range[2] || proof.column < range[1] || proof.column > range[3] || !cells.insert((proof.row, proof.column))) {
            return Err("TABLE_THEME_INVALID: style proof does not own a unique last-row cell".into());
        }
    }
    let columns = source::columns(root)?;
    let ids = columns.into_iter().map(|column| source::positive_id(column, "id")).collect::<Result<std::collections::BTreeSet<_>, _>>()?;
    let unique = state.columns.iter().map(|column| column.office_column_id).collect::<std::collections::BTreeSet<_>>();
    if state.columns.len() != ids.len() || unique != ids { return Err("TABLE_VIEW_INVALID: column identities do not match current native table".into()); }
    for column in &state.columns { if let Some(source) = &column.public_source { source.validate()?; } }
    let hidden = state.columns.iter().filter_map(|column| column.totals_cell_source.as_ref().map(|saved| (column.office_column_id.to_string(), saved))).collect::<std::collections::BTreeMap<_, _>>();
    crate::table_totals_source::validate_footer_bytes(&hidden)?;
    for column in &state.columns { if let Some(saved) = &column.totals_cell_source {
        let columns = source::columns(root)?;
        let (index, native) = columns.into_iter().enumerate().find(|(_, native)| source::positive_id(native, "id").ok() == Some(column.office_column_id)).ok_or("TABLE_TOTALS_SOURCE_INVALID: missing native column")?;
        saved.validate(root, native, index)?;
    } }
    if let Some(sort) = &state.sort_info {
        let unique = sort.criteria.iter().map(|criterion| crate::sheet_sort_state::level_identity(criterion.office_column_id, criterion.by.as_ref())).collect::<std::collections::BTreeSet<_>>();
        if sort.criteria.len() > 64 || unique.len() != sort.criteria.len() || sort.criteria.iter().any(|criterion|
            !ids.contains(&criterion.office_column_id) || criterion.by.as_ref().is_some_and(|by| by.native_kind().is_err())) || sort.locale.as_ref().is_some_and(|locale| locale.is_empty() || locale.len() > 256) {
            return Err("TABLE_VIEW_INVALID: invalid sort columns or locale".into());
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    fn root() -> Element {
        source::parse_xml(&format!("<table xmlns=\"{}\" id=\"31\" ref=\"A1:B4\"><autoFilter ref=\"A1:B4\"><filterColumn colId=\"0\" hiddenButton=\"1\"/></autoFilter><tableColumns count=\"2\"><tableColumn id=\"7\" name=\"A\"/><tableColumn id=\"9\" name=\"B\"/></tableColumns></table>", crate::conditional_format_xml::MAIN_NAMESPACE)).unwrap()
    }
    #[test]
    fn source_unknown_properties_do_not_invalidate_view_but_button_changes_do() {
        let before = root(); let mut after = before.clone();
        after.set_attr("displayName", "Renamed");
        assert_eq!(fingerprint(&before).unwrap(), fingerprint(&after).unwrap());
        after.child_mut("autoFilter").unwrap().children[0].set_attr("hiddenButton", "0");
        assert_ne!(fingerprint(&before).unwrap(), fingerprint(&after).unwrap());
    }
    #[test]
    fn missing_duplicate_and_foreign_sort_identities_are_rejected() {
        let root = root();
        let mut state = TableViewState { show_auto_filter: Some(false), columns: vec![ColumnView { office_column_id: 7, show_filter_button: Some(true), public_source: None, totals_cell_source: None },
            ColumnView { office_column_id: 9, show_filter_button: None, public_source: None, totals_cell_source: None }], sort_info: Some(SortInfo { criteria: vec![SortCriterion { office_column_id: 9, direction: SortDirection::Descending, by: None }], locale: None }), theme: None, meta: None };
        validate(&state, &root).unwrap();
        state.sort_info.as_mut().unwrap().criteria.push(SortCriterion { office_column_id: 9, direction: SortDirection::Ascending, by: None });
        assert!(validate(&state, &root).is_err()); state.sort_info.as_mut().unwrap().criteria.pop();
        state.sort_info.as_mut().unwrap().criteria[0].office_column_id = 11; assert!(validate(&state, &root).is_err());
    }
    #[test]
    fn table_meta_uses_the_same_json_budget_as_column_metadata_and_follows_current_table_ownership() {
        let root = root();
        let mut state = TableViewState { show_auto_filter: None, columns: vec![ColumnView { office_column_id: 7, show_filter_button: None, public_source: None, totals_cell_source: None },
            ColumnView { office_column_id: 9, show_filter_button: None, public_source: None, totals_cell_source: None }], sort_info: None, theme: None,
            meta: Some(serde_json::from_value(serde_json::json!({"title":"A <&> 😀","count":0,"enabled":false,"list":[1,"1",null]})).unwrap()) };
        validate(&state, &root).unwrap(); let encoded = serde_json::to_string(&state).unwrap();
        let reopened: TableViewState = serde_json::from_str(&encoded).unwrap(); assert_eq!(reopened.meta, state.meta);
        state.meta.as_mut().unwrap().insert("large".into(), serde_json::json!("x".repeat(1024 * 1024)));
        assert!(validate(&state, &root).is_err());
    }
}
