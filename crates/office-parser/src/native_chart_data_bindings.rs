//! Source vector bindings are data coordinates, never an independent evaluator.
//! Workbook normalization writes formulas into one canonical data worksheet.
use super::*;
use serde::Serialize;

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
fn bound(node: Option<&Node>, workbook: &rxls::Workbook) -> Option<(String, u32, u16, u32, u16)> {
    let value = reference(node?).and_then(range)?;
    workbook.sheets.iter().any(|sheet| sheet.name == value.0).then_some(value)
}
fn vector_binding(node: Option<&Node>, workbook: &rxls::Workbook, field: usize, target_row: usize,
    header: bool) -> Result<Option<Binding>, String> {
    let Some((name, a, b, c, d)) = bound(node, workbook) else { return Ok(None); };
    if a != c && b != d { return Err(invalid("bound chart field is not a vector")); }
    let count = if header { 1 } else { (u64::from(c - a + 1) * u64::from(d - b + 1)) as usize };
    let numeric = node.is_some_and(|node| matches!(body(node).name.as_str(), "numRef" | "numLit"));
    Ok(Some(Binding { field_index: field, target_start_row: target_row, count, source_sheet_name: name,
        source_start_row: a, source_start_col: b, source_row_step: u32::from(a != c),
        source_col_step: u16::from(b != d), blank: if numeric && !header { "gap" } else { "empty" } }))
}
fn push_vector(result: &mut Vec<Binding>, node: Option<&Node>, workbook: &rxls::Workbook,
    field: usize, target_row: usize, header: bool) -> Result<(), String> {
    if let Some(binding) = vector_binding(node, workbook, field, target_row, header)? { result.push(binding); }
    Ok(())
}
fn category_bindings(result: &mut Vec<Binding>, node: Option<&Node>, workbook: &rxls::Workbook,
    fields: &[usize], count: usize) -> Result<(), String> {
    let Some(node) = node else { return Ok(()); };
    if body(node).name != "multiLvlStrRef" {
        return push_vector(result, Some(node), workbook, *fields.first().ok_or_else(|| invalid("category binding has no field"))?, 1, false);
    }
    let Some((name, a, b, c, d)) = bound(Some(node), workbook) else { return Ok(()); };
    let rows = (c - a + 1) as usize; let columns = usize::from(d - b + 1);
    let vertical = rows == count && columns == fields.len();
    let horizontal = columns == count && rows == fields.len();
    if !vertical && !horizontal { return Ok(()); } // This projection used its native cache.
    for (level, field) in fields.iter().copied().enumerate() {
        result.push(Binding { field_index: field, target_start_row: 1, count, source_sheet_name: name.clone(),
            source_start_row: a + if horizontal { level as u32 } else { 0 },
            source_start_col: b + if vertical { level as u16 } else { 0 },
            source_row_step: u32::from(vertical), source_col_step: u16::from(!vertical), blank: "empty" });
    }
    Ok(())
}
pub(super) fn project(root: &Node, workbook: &rxls::Workbook, payload: &ChartPayload,
    projected: &Projection) -> Result<Vec<Binding>, String> {
    let series = native_series(root)?;
    let mut result = Vec::new();
    if payload.kind == "bubble" && series.len() > 1 {
        let mut offset = 1usize;
        for (index, series) in series.into_iter().enumerate() {
            let x = vector(child(series, "xVal"), Some(workbook))?;
            let y = vector(child(series, "yVal"), Some(workbook))?;
            let sizes = vector(child(series, "bubbleSize"), Some(workbook))?;
            let count = x.len().max(y.len()).max(sizes.len());
            let group = projected.options.named_series.get(index).ok_or_else(|| invalid("bubble binding has no group owner"))?;
            let name_field = group.style.extensions.get("nameField").and_then(Value::as_u64)
                .and_then(|field| usize::try_from(field).ok()).ok_or_else(|| invalid("bubble binding has no name owner"))?;
            push_vector(&mut result, child(series, "tx"), workbook, name_field, 0, true)?;
            for (field, node) in [(0, child(series, "xVal")), (1, child(series, "yVal")), (2, child(series, "bubbleSize"))] {
                if let Some(mut binding) = vector_binding(node, workbook, field, offset, false)? {
                    binding.count = binding.count.min(count); if binding.count > 0 { result.push(binding); }
                }
            }
            for (error_index, error) in projected.options.error_bars.iter()
                .filter(|error| error.series_name.as_deref() == Some(group.name.as_str())).enumerate() {
                if error.value_type != "cust" { continue; }
                let source = children(series, "errBars").nth(error_index).ok_or_else(|| invalid("grouped error binding source is missing"))?;
                for (field, node) in [(error.plus_index, child(source, "plus")), (error.minus_index, child(source, "minus"))] {
                    if let Some(field) = field {
                        if let Some(mut binding) = vector_binding(node, workbook, field, offset, false)? {
                            binding.count = binding.count.min(count); if binding.count > 0 { result.push(binding); }
                        }
                    }
                }
            }
            offset += count;
        }
        return Ok(result);
    }
    for (index, series) in series.iter().enumerate() {
        let field = *projected.value_fields.get(index).ok_or_else(|| invalid("binding has no projected value identity"))?;
        let values_node = child(series, "yVal").or_else(|| child(series, "val"));
        let count = vector(values_node, Some(workbook))?.len();
        let categories = projected.series_to_category.get(field.to_string()).and_then(Value::as_array)
            .ok_or_else(|| invalid("binding has no projected category identity"))?
            .iter().map(|value| value.as_u64().and_then(|value| usize::try_from(value).ok())
                .ok_or_else(|| invalid("category binding identity is invalid"))).collect::<Result<Vec<_>, _>>()?;
        category_bindings(&mut result, child(series, "xVal").or_else(|| child(series, "cat")), workbook, &categories, count)?;
        push_vector(&mut result, child(series, "tx"), workbook, field, 0, true)?;
        push_vector(&mut result, values_node, workbook, field, 1, false)?;
        for (index, error) in projected.options.error_bars.iter().filter(|error| error.series_index == field).enumerate() {
            if error.value_type != "cust" { continue; }
            let source = children(series, "errBars").nth(index).ok_or_else(|| invalid("error binding source is missing"))?;
            if let Some(field) = error.plus_index { push_vector(&mut result, child(source, "plus"), workbook, field, 1, false)?; }
            if let Some(field) = error.minus_index { push_vector(&mut result, child(source, "minus"), workbook, field, 1, false)?; }
        }
        if payload.kind == "bubble" {
            if let Some(field) = projected.options.mapping.as_ref().and_then(|mapping| mapping.bubble.as_ref()).and_then(|mapping| mapping.size_index) {
                push_vector(&mut result, child(series, "bubbleSize"), workbook, field, 1, false)?;
            }
        }
    }
    Ok(result)
}
