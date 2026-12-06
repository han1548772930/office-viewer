//! Source vector bindings are data coordinates, never an independent evaluator.
//! Workbook normalization writes formulas into one canonical data worksheet.
use super::*;
use serde::Serialize;

#[path = "native_chart_formula_projection.rs"]
mod formula_projection;

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct Binding {
    field_index: usize,
    target_start_row: usize,
    count: usize,
    source_sheet_name: String,
    source_start_row: u32,
    source_start_col: u16,
    source_row_step: u32,
    source_col_step: u16,
    blank: &'static str,
}
fn vector_binding(
    node: Option<&Node>,
    workbook: &rxls::Workbook,
    field: usize,
    target_row: usize,
    header: bool,
) -> Result<Option<Binding>, String> {
    let Some((sheet, a, b, c, d)) = node.and_then(|node| workbook_range(node, workbook)) else {
        return Ok(None);
    };
    if a != c && b != d {
        return Ok(None);
    }
    let count = if header {
        1
    } else {
        (u64::from(c - a + 1) * u64::from(d - b + 1)) as usize
    };
    let numeric = node.is_some_and(|node| matches!(body(node).name.as_str(), "numRef" | "numLit"));
    Ok(Some(Binding {
        field_index: field,
        target_start_row: target_row,
        count,
        source_sheet_name: sheet.name.clone(),
        source_start_row: a,
        source_start_col: b,
        source_row_step: u32::from(a != c),
        source_col_step: u16::from(b != d),
        blank: if numeric && !header { "gap" } else { "empty" },
    }))
}
fn push_vector(
    result: &mut Vec<Binding>,
    node: Option<&Node>,
    workbook: &rxls::Workbook,
    field: usize,
    target_row: usize,
    header: bool,
) -> Result<(), String> {
    if let Some(binding) = vector_binding(node, workbook, field, target_row, header)? {
        result.push(binding);
    }
    Ok(())
}
fn category_bindings(
    result: &mut Vec<Binding>,
    node: Option<&Node>,
    values: Option<&Node>,
    workbook: &rxls::Workbook,
    fields: &[usize],
    count: usize,
) -> Result<(), String> {
    let Some(node) = node else {
        return Ok(());
    };
    if body(node).name != "multiLvlStrRef" {
        return push_vector(
            result,
            Some(node),
            workbook,
            *fields
                .first()
                .ok_or_else(|| invalid("category binding has no field"))?,
            1,
            false,
        );
    }
    let Some((sheet, a, b, _, _)) = workbook_range(node, workbook) else {
        return Ok(());
    };
    let Some((vertical, levels)) = category_columns(node, values, workbook, count) else {
        return Ok(());
    };
    if levels != fields.len() {
        return Ok(());
    } // This projection used its native cache.
    for (level, field) in fields.iter().copied().enumerate() {
        result.push(Binding {
            field_index: field,
            target_start_row: 1,
            count,
            source_sheet_name: sheet.name.clone(),
            source_start_row: a + if !vertical { level as u32 } else { 0 },
            source_start_col: b + if vertical { level as u16 } else { 0 },
            source_row_step: u32::from(vertical),
            source_col_step: u16::from(!vertical),
            blank: "empty",
        });
    }
    Ok(())
}
pub(super) fn project(
    root: &Node,
    workbook: &rxls::Workbook,
    payload: &ChartPayload,
    projected: &Projection,
) -> Result<Vec<Binding>, String> {
    let series = native_series(root)?;
    let mut result = Vec::new();
    if payload.kind == "bubble" && series.len() > 1 {
        let mut offset = 1usize;
        for (index, series) in series.into_iter().enumerate() {
            let x = vector(child(series, "xVal"), Some(workbook))?;
            let y = vector(child(series, "yVal"), Some(workbook))?;
            let sizes = vector(child(series, "bubbleSize"), Some(workbook))?;
            let count = x.len().max(y.len()).max(sizes.len());
            let group = projected
                .options
                .named_series
                .get(index)
                .ok_or_else(|| invalid("bubble binding has no group owner"))?;
            let name_field = group
                .style
                .name_field
                .ok_or_else(|| invalid("bubble binding has no name owner"))?;
            push_vector(
                &mut result,
                child(series, "tx"),
                workbook,
                name_field,
                0,
                true,
            )?;
            for (field, node) in [
                (0, child(series, "xVal")),
                (1, child(series, "yVal")),
                (2, child(series, "bubbleSize")),
            ] {
                if let Some(mut binding) = vector_binding(node, workbook, field, offset, false)? {
                    binding.count = binding.count.min(count);
                    if binding.count > 0 {
                        result.push(binding);
                    }
                }
            }
            for (error_index, error) in projected
                .options
                .error_bars
                .iter()
                .filter(|error| error.series_name.as_deref() == Some(group.name.as_str()))
                .enumerate()
            {
                if error.value_type != "cust" {
                    continue;
                }
                let source = children(series, "errBars")
                    .nth(error_index)
                    .ok_or_else(|| invalid("grouped error binding source is missing"))?;
                for (field, node) in [
                    (error.plus_index, child(source, "plus")),
                    (error.minus_index, child(source, "minus")),
                ] {
                    if let Some(field) = field {
                        if let Some(mut binding) =
                            vector_binding(node, workbook, field, offset, false)?
                        {
                            binding.count = binding.count.min(count);
                            if binding.count > 0 {
                                result.push(binding);
                            }
                        }
                    }
                }
            }
            offset += count;
        }
        return Ok(result);
    }
    for (index, series) in series.iter().enumerate() {
        let field = *projected
            .value_fields
            .get(index)
            .ok_or_else(|| invalid("binding has no projected value identity"))?;
        let values_node = child(series, "yVal").or_else(|| child(series, "val"));
        let count = vector(values_node, Some(workbook))?.len();
        let categories = projected
            .series_to_category
            .get(field.to_string())
            .and_then(Value::as_array)
            .ok_or_else(|| invalid("binding has no projected category identity"))?
            .iter()
            .map(|value| {
                value
                    .as_u64()
                    .and_then(|value| usize::try_from(value).ok())
                    .ok_or_else(|| invalid("category binding identity is invalid"))
            })
            .collect::<Result<Vec<_>, _>>()?;
        category_bindings(
            &mut result,
            child(series, "xVal").or_else(|| child(series, "cat")),
            values_node,
            workbook,
            &categories,
            count,
        )?;
        push_vector(&mut result, child(series, "tx"), workbook, field, 0, true)?;
        push_vector(&mut result, values_node, workbook, field, 1, false)?;
        for (index, error) in projected
            .options
            .error_bars
            .iter()
            .filter(|error| error.series_index == field)
            .enumerate()
        {
            if error.value_type != "cust" {
                continue;
            }
            let source = children(series, "errBars")
                .nth(index)
                .ok_or_else(|| invalid("error binding source is missing"))?;
            if let Some(field) = error.plus_index {
                push_vector(
                    &mut result,
                    child(source, "plus"),
                    workbook,
                    field,
                    1,
                    false,
                )?;
            }
            if let Some(field) = error.minus_index {
                push_vector(
                    &mut result,
                    child(source, "minus"),
                    workbook,
                    field,
                    1,
                    false,
                )?;
            }
        }
        if payload.kind == "bubble" {
            if let Some(field) = projected
                .options
                .mapping
                .as_ref()
                .and_then(|mapping| mapping.bubble.as_ref())
                .and_then(|mapping| mapping.size_index)
            {
                push_vector(
                    &mut result,
                    child(series, "bubbleSize"),
                    workbook,
                    field,
                    1,
                    false,
                )?;
            }
        }
    }
    Ok(result)
}

/// Read the current formats through the same coordinates as the chart values.
pub(super) fn formatted_data(
    root: &Node,
    workbook: &rxls::Workbook,
    payload: &ChartPayload,
    projected: &Projection,
) -> Result<serde_json::Map<String, Value>, String> {
    let bindings = project(root, workbook, payload, projected)?;
    let mut cells = serde_json::Map::new();
    let mut displayed = Vec::new();
    let mut formulas = formula_projection::Projection::new(&bindings, workbook);
    for binding in &bindings {
        let Some(sheet) = workbook
            .sheets
            .iter()
            .find(|sheet| sheet.name == binding.source_sheet_name)
        else {
            continue;
        };
        for step in 0..binding.count {
            let target_row = binding.target_start_row + step;
            if target_row > projected.records.len() || binding.field_index >= projected.fields.len()
            {
                continue;
            }
            let source_row = binding.source_start_row + step as u32 * binding.source_row_step;
            let source_column =
                binding.source_start_col as usize + step * binding.source_col_step as usize;
            let Ok(source_column) = u16::try_from(source_column) else {
                continue;
            };
            let pattern = sheet
                .resolved_cell_style(source_row, source_column)
                .and_then(|style| style.num_fmt)
                .filter(|pattern| !pattern.is_empty() && !pattern.eq_ignore_ascii_case("General"))
                .filter(|pattern| pattern.encode_utf16().count() <= 4096);
            let formula = formulas.project(sheet, source_row, source_column, target_row);
            if pattern.is_none() && formula.is_none() {
                continue;
            }
            let mut authored = serde_json::Map::new();
            if let Some(pattern) = pattern.as_ref() {
                authored.insert("numberFormat".into(), json!(pattern));
            }
            if let Some((formula, cached_type)) = formula {
                authored.insert("formula".into(), json!(formula));
                authored.insert("cachedDataType".into(), json!(cached_type));
            }
            let key = format!("{target_row}:{}", binding.field_index);
            cells.insert(key, Value::Object(authored));
            if pattern.is_some()
                && target_row != 0
                && let Some(text) = sheet.formatted(source_row, source_column)
                && text.encode_utf16().count() <= 32768
            {
                displayed.push((target_row - 1, binding.field_index, text));
            }
        }
    }
    let mut data = serde_json::Map::new();
    if !cells.is_empty() {
        data.insert("cells".to_owned(), Value::Object(cells));
    }
    if !displayed.is_empty() {
        let mut rows = vec![vec![Value::Null; projected.fields.len()]; projected.records.len()];
        for (row, field, text) in displayed {
            rows[row][field] = json!(text);
        }
        data.insert("formattedRecords".to_owned(), json!(rows));
    }
    Ok(data)
}
