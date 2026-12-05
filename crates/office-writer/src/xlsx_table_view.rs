use office_io_common::{conditional_format_xml::{self as xml, Element}, sheet_table_source as source, table_view as contract};
use super::{TableInput, bounds};
use crate::{ExportError, ExportWarning};

pub(super) fn patch_sort(root: &mut Element, table: &TableInput, registry: &mut super::super::StyleRegistry, warnings: &mut Vec<ExportWarning>) -> Result<(), ExportError> {
    let Some(sort) = &table.sort_info else { return Ok(()); };
    root.replace_children(|node| source::spreadsheet(node, "sortState"), vec![]);
    if let Some(filter) = root.child_mut("autoFilter") { filter.replace_children(|node| source::spreadsheet(node, "sortState"), vec![]); }
    let (r1, c1, r2, c2) = bounds(&table.range).ok_or_else(|| ExportError::invalid("invalid table sort range"))?;
    let first = r1 + u32::from(table.show_header_row);
    let last = r2.checked_sub(u32::from(table.show_totals_row));
    if sort.criteria.is_empty() || last.is_none_or(|last| first > last) { return Ok(()); }
    let last = last.unwrap();
    let mut seen = std::collections::BTreeSet::new();
    let mut state = Element::new(xml::MAIN_NAMESPACE, "sortState");
    let reference = |column: u32, end: u32| format!("{}{}:{}{}", super::super::column_name(column), first + 1, super::super::column_name(end), last + 1);
    state.set_attr("ref", reference(c1, c2));
    for criterion in &sort.criteria {
        let index = table.columns.iter().position(|column| column.id == criterion.column_id).ok_or_else(|| ExportError::invalid("TABLE_SORT_INVALID: missing sort column identity"))?;
        if !seen.insert(office_io_common::sheet_sort_state::level_identity(index, criterion.by.as_ref())) { return Err(ExportError::invalid("TABLE_SORT_INVALID: duplicate sort level")); }
        let mut condition = Element::new(xml::MAIN_NAMESPACE, "sortCondition"); condition.set_attr("ref", reference(c1 + index as u32, c1 + index as u32));
        condition.set_attr("descending", if matches!(criterion.direction, contract::SortDirection::Descending) { "1" } else { "0" });
        if let Some(by) = &criterion.by {
            let (fill, color) = by.rgb();
            condition.set_attr("sortBy", by.native_kind().map_err(ExportError::invalid)?);
            let dxf = super::super::auto_filter::register_differential_color(registry, fill, color).map_err(ExportError::invalid)?;
            condition.set_attr("dxfId", dxf.to_string());
        }
        state.push(condition);
    }
    if sort.locale.is_some() { warnings.push(ExportWarning::new("TABLE_SORT_LOCALE", "Native table sort metadata retains key directions; the authored locale is stored in the project extension because Office collation is application-dependent.")); }
    root.push(state); Ok(())
}

pub(super) fn patch_snapshot(root: &mut Element, table: &TableInput, registry: &super::super::StyleRegistry) -> Result<(), ExportError> {
    if let Some(source) = &table.totals_row_source {
        office_io_common::table_totals_source::validate_footer_bytes(source).map_err(ExportError::invalid)?;
        if source.version != 1 || table.show_totals_row || source.columns.keys().any(|id| !table.columns.iter().any(|column| &column.id == id)) {
            return Err(ExportError::invalid("TABLE_TOTALS_SOURCE_INVALID: hidden footer version or stable column ownership is invalid"));
        }
    }
    let columns = table.columns.iter().map(|column| column.office_column_id.map(|office_column_id| contract::ColumnView { office_column_id, show_filter_button: column.show_filter_button,
        public_source: column.public_source.clone(), totals_cell_source: table.totals_row_source.as_ref().and_then(|source| source.columns.get(&column.id)).cloned() })
        .ok_or_else(|| ExportError::invalid("TABLE_VIEW_INVALID: unprepared column identity"))).collect::<Result<Vec<_>, _>>()?;
    let sort_info = table.sort_info.as_ref().map(|sort| {
        let criteria = sort.criteria.iter().map(|criterion| table.columns.iter().find(|column| column.id == criterion.column_id).and_then(|column| column.office_column_id)
            .map(|office_column_id| contract::SortCriterion { office_column_id, direction: criterion.direction, by: criterion.by.clone() })
            .ok_or_else(|| ExportError::invalid("TABLE_SORT_INVALID: missing sort column identity"))).collect::<Result<Vec<_>, _>>()?;
        Ok::<_, ExportError>(contract::SortInfo { criteria, locale: sort.locale.clone() })
    }).transpose()?;
    let mut theme = table.theme_projection.clone();
    if let Some(theme) = &mut theme {
        let info = root.child("tableStyleInfo").ok_or_else(|| ExportError::invalid("TABLE_THEME_INVALID: missing table style info"))?;
        theme.fingerprint = super::super::table_theme::projection_fingerprint(info, theme, registry)?;
    }
    let state = contract::TableViewState { show_auto_filter: table.show_auto_filter, columns, sort_info, theme, meta: table.meta.clone() };
    contract::validate(&state, root).map_err(ExportError::invalid)?;
    let fingerprint = contract::fingerprint(root).map_err(ExportError::invalid)?;
    let text = office_io_common::xml_json::text(&state).map_err(|error| ExportError::invalid(error.to_string()))?;
    let mut extensions = root.child("extLst").cloned().unwrap_or_else(|| Element::new(xml::MAIN_NAMESPACE, "extLst"));
    extensions.replace_children(|node| source::spreadsheet(node, "ext") && node.attribute_ns("", "uri") == Some(contract::EXTENSION_URI), vec![]);
    let mut extension = Element::new(xml::MAIN_NAMESPACE, "ext"); extension.set_attr("uri", contract::EXTENSION_URI);
    let mut snapshot = Element::new(contract::NAMESPACE, "tableView"); snapshot.set_attr("version", "1"); snapshot.set_attr("fingerprint", fingerprint); snapshot.set_text(&text);
    extension.push(snapshot); extensions.push(extension);
    root.replace_children(|node| source::spreadsheet(node, "extLst"), vec![extensions]); Ok(())
}
