use office_io_common::{conditional_format_xml::Element, sheet_table_source as source, table_view as contract};
use serde_json::{Value, json};

pub(super) fn restore(root: &Element, table: &mut Value, warnings: &mut Vec<String>, themes: Option<&super::themes::TableThemes>) -> Result<(), String> {
    let Some(extensions) = root.child("extLst") else { return native_sort(root, table); };
    let extensions = extensions.children.iter().filter(|node| source::spreadsheet(node, "ext") && node.attribute_ns("", "uri") == Some(contract::EXTENSION_URI)).collect::<Vec<_>>();
    if extensions.is_empty() { return native_sort(root, table); }
    let read = || -> Result<contract::TableViewState, String> {
        if extensions.len() != 1 { return Err("duplicate table view snapshots".into()); }
        let snapshots = extensions[0].children.iter().filter(|node| node.is(contract::NAMESPACE, "tableView")).collect::<Vec<_>>();
        if snapshots.len() != 1 || snapshots[0].attribute_ns("", "version") != Some("1") || !snapshots[0].children.is_empty() { return Err("invalid table view snapshot".into()); }
        let snapshot = snapshots[0];
        let state: contract::TableViewState = serde_json::from_str(&snapshot.text).map_err(|error| error.to_string())?;
        contract::validate(&state, root)?;
        if snapshot.attribute_ns("", "fingerprint") != Some(contract::fingerprint(root)?.as_str()) { return Err("native table controls or sort state changed".into()); }
        Ok(state)
    };
    let state = match read() { Ok(state) => state, Err(error) => {
        if error.starts_with("TABLE_TOTALS_SOURCE") || extensions.iter().any(|extension| extension.children.iter().any(|node| node.text.contains("\"totalsCellSource\""))) {
            return Err(format!("TABLE_TOTALS_SOURCE_INVALID: hidden author content cannot be discarded after a stale or invalid table snapshot: {error}"));
        }
        warnings.push(format!("TABLE_VIEW_SNAPSHOT_STALE: {error}; current Office state takes precedence")); return native_sort(root, table);
    } };
    if let Some(meta) = state.meta { table["meta"] = json!(meta); }
    if let Some(theme) = state.theme {
        let current = root.child("tableStyleInfo").ok_or_else(|| "TABLE_THEME_INVALID: missing table style info".to_owned())
            .and_then(|info| themes.ok_or_else(|| "TABLE_THEME_INVALID: table style resources unavailable".to_owned()).and_then(|themes| themes.fingerprint(info, &theme)));
        match current {
            Ok(fingerprint) if fingerprint == theme.fingerprint => {
                if let Some(name) = theme.catalog_name.as_deref().filter(|name| themes.and_then(|themes| themes.catalog_author(name)).is_some_and(|entry| entry.definition == theme.definition)) {
                    table["projectTableCatalogName"] = json!(name);
                }
                table["styleName"] = json!(theme.name); table["styleDefinition"] = json!(theme.definition);
                table["projectTableCellStyles"] = json!(theme.cell_styles);
                for (name, value) in theme.flags { if value.is_null() { if let Some(table) = table.as_object_mut() { table.remove(&name); } } else { table[name] = value; } }
            }
            _ => warnings.push("TABLE_THEME_SNAPSHOT_STALE: current native style or differential formats take precedence".into()),
        }
    }
    table["showAutoFilter"] = json!(state.show_auto_filter.unwrap_or(true));
    let mut totals_sources = serde_json::Map::new();
    for column in table["columns"].as_array_mut().into_iter().flatten() {
        let native_id = column["officeColumnId"].as_u64();
        if let Some(saved) = state.columns.iter().find(|saved| Some(u64::from(saved.office_column_id)) == native_id) {
            match saved.show_filter_button { Some(show) => column["showFilterButton"] = json!(show), None => { if let Some(column) = column.as_object_mut() { column.remove("showFilterButton"); } } }
            if let Some(source) = &saved.public_source { column["publicSource"] = json!(source); }
            if let Some(source) = &saved.totals_cell_source { if let Some(id) = column["id"].as_str() { totals_sources.insert(id.into(), json!(source)); } }
        }
    }
    if !totals_sources.is_empty() { table["totalsRowSource"] = json!({"version":1,"columns":totals_sources}); }
    if let Some(sort) = state.sort_info {
        let criteria = sort.criteria.iter().map(|criterion| {
            let column = table["columns"].as_array().and_then(|columns| columns.iter().find(|column| column["officeColumnId"].as_u64() == Some(u64::from(criterion.office_column_id))))
                .ok_or("table sort column no longer exists")?;
            let mut key = json!({ "columnId": column["id"], "direction": criterion.direction });
            if let Some(by) = &criterion.by { key["by"] = json!(by); }
            Ok::<_, String>(key)
        }).collect::<Result<Vec<_>, _>>()?;
        let mut value = json!({ "criteria": criteria }); if let Some(locale) = sort.locale { value["locale"] = json!(locale); }
        table["sortInfo"] = value;
    } else { native_sort(root, table)?; }
    Ok(())
}

fn native_sort(root: &Element, table: &mut Value) -> Result<(), String> {
    let state = root.child("sortState").or_else(|| root.child("autoFilter").and_then(|filter| filter.child("sortState")));
    let Some(state) = state else { return Ok(()); };
    if source::flag(state, "columnSort")?.unwrap_or(false) { return Ok(()); }
    let Some(bounds) = table["range"].as_object() else { return Ok(()); };
    let start = bounds.get("startCol").and_then(Value::as_u64).unwrap_or(0);
    let mut criteria = Vec::new();
    let mut seen = std::collections::BTreeSet::new();
    for condition in state.children.iter().filter(|node| source::spreadsheet(node, "sortCondition")) {
        if condition.attrs.get("sortBy").is_some_and(|value| value != "value") { return Ok(()); }
        let range = condition.attrs.get("ref").and_then(|reference| source::range(reference)).ok_or("invalid native table sort key")?;
        if range[1] != range[3] || u64::from(range[1]) < start { return Ok(()); }
        if !seen.insert(range[1]) { return Ok(()); }
        let Some(column) = table["columns"].get((u64::from(range[1]) - start) as usize) else { return Ok(()); };
        criteria.push(json!({ "columnId": column["id"], "direction": if source::flag(condition, "descending")?.unwrap_or(false) { "descending" } else { "ascending" } }));
    }
    if !criteria.is_empty() { table["sortInfo"] = json!({ "criteria": criteria }); }
    Ok(())
}

/// Resolve sort colors from the current styles part, not from the project snapshot.
pub(super) fn restore_color_sort(
    node: &office_io_common::OfficeFilterNode, table: &mut Value, colors: &crate::sheet_filter_color::FilterColors,
) -> Result<(), String> {
    use office_io_common::sheet_sort_state::{Orientation, WorksheetSort};
    let saved = table.as_object_mut().and_then(|table| table.remove("sortInfo"));
    let state = WorksheetSort::from_office(node, |key| colors.decode_sort(key))?;
    let start = table["range"]["startCol"].as_u64().ok_or("invalid table sort range")?;
    let top = table["range"]["startRow"].as_u64().ok_or("invalid table sort range")?;
    let last = table["range"]["endRow"].as_u64().ok_or("invalid table sort range")?;
    let end = table["range"]["endCol"].as_u64().ok_or("invalid table sort range")?;
    if state.orientation != Orientation::TopToBottom || u64::from(state.range.start_col) != start
        || u64::from(state.range.end_col) != end
        || u64::from(state.range.start_row) != top + u64::from(table["showHeaderRow"] == true)
        || u64::from(state.range.end_row) + u64::from(table["showTotalsRow"] == true) != last
    { return Err("color sort does not match the current table body".into()); }
    let criteria = state.criteria.iter().map(|key| {
        let column = table["columns"].get((u64::from(key.column) - start) as usize).ok_or("table sort column no longer exists")?;
        let mut criterion = json!({ "columnId": column["id"], "direction": key.direction });
        if let Some(by) = &key.by { criterion["by"] = json!(by); }
        Ok::<_, String>(criterion)
    }).collect::<Result<Vec<_>, _>>()?;
    let mut value = json!({ "criteria": criteria });
    if let Some(saved) = saved.filter(|saved| saved["criteria"] == value["criteria"])
        && let Some(locale) = saved.get("locale") { value["locale"] = locale.clone(); }
    table["sortInfo"] = value;
    Ok(())
}
