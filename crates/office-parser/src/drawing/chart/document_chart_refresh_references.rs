//! Formula and field bindings for refreshing a Word chart from an explicitly selected workbook.

use super::{Projection, body, child, children, invalid, native_series, reference};
use crate::model::ChartPayload;
use office_io_common::chart_xml::Node;
use serde::Serialize;
use serde_json::Value;

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct RefreshReference<'a> {
    formula: &'a str,
    fields: Vec<usize>,
    series_field: usize,
    kind: &'static str,
    #[serde(skip_serializing_if = "Option::is_none")]
    series_name: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    implicit_size: Option<bool>,
}

fn push<'a>(
    result: &mut Vec<RefreshReference<'a>>,
    source: Option<&'a Node>,
    fields: Vec<usize>,
    series_field: usize,
    kind: &'static str,
) {
    if let Some(formula) = source.and_then(reference) {
        result.push(RefreshReference {
            formula,
            fields,
            series_field,
            kind,
            series_name: None,
            implicit_size: None,
        });
    }
}

pub(crate) fn reference_plan<'a>(
    root: &'a Node,
    payload: &ChartPayload,
    projected: &Projection,
) -> Result<Vec<RefreshReference<'a>>, String> {
    let native = native_series(root)?;
    let grouped = payload.kind == "bubble" && native.len() > 1;
    let mut result = Vec::new();
    for (index, series) in native.into_iter().enumerate() {
        let start = result.len();
        let group = if grouped {
            Some(
                projected
                    .options
                    .named_series
                    .get(index)
                    .ok_or_else(|| invalid("bubble refresh lost its series owner"))?,
            )
        } else {
            None
        };
        let field = *projected
            .value_fields
            .get(if grouped { 0 } else { index })
            .ok_or_else(|| invalid("refresh plan has no value field"))?;
        let header = match group {
            Some(owner) => owner
                .style
                .name_field
                .ok_or_else(|| invalid("bubble refresh lost its name field"))?,
            None => field,
        };
        let categories = if grouped {
            vec![projected.category_field]
        } else {
            projected
                .series_to_category
                .get(field.to_string())
                .and_then(Value::as_array)
                .ok_or_else(|| invalid("refresh plan has no category fields"))?
                .iter()
                .map(|value| {
                    value
                        .as_u64()
                        .and_then(|value| usize::try_from(value).ok())
                        .ok_or_else(|| invalid("refresh category field identity is invalid"))
                })
                .collect::<Result<Vec<_>, _>>()?
        };
        let category = child(series, "xVal").or_else(|| child(series, "cat"));
        let category_kind = if category.is_some_and(|node| body(node).name == "multiLvlStrRef") {
            "levels"
        } else {
            "points"
        };
        push(
            &mut result,
            child(series, "tx"),
            vec![header],
            field,
            "header",
        );
        push(
            &mut result,
            child(series, "yVal").or_else(|| child(series, "val")),
            vec![field],
            field,
            "points",
        );
        push(&mut result, category, categories, field, category_kind);
        for (index, error) in projected
            .options
            .error_bars
            .iter()
            .filter(|error| {
                error.series_index == field
                    && group.is_none_or(|owner| error.series_name.as_ref() == Some(&owner.name))
            })
            .enumerate()
        {
            if error.value_type != "cust" {
                continue;
            }
            let source = children(series, "errBars")
                .nth(index)
                .ok_or_else(|| invalid("refresh error source is missing"))?;
            for (tag, target) in [("plus", error.plus_index), ("minus", error.minus_index)] {
                if let Some(target) = target {
                    push(
                        &mut result,
                        child(source, tag),
                        vec![target],
                        field,
                        "points",
                    );
                }
            }
        }
        if let Some(size) = projected
            .options
            .mapping
            .as_ref()
            .and_then(|mapping| mapping.bubble.as_ref())
            .and_then(|mapping| mapping.size_index)
        {
            push(
                &mut result,
                child(series, "bubbleSize"),
                vec![size],
                field,
                "points",
            );
        }
        if let Some(owner) = group {
            let implicit_size = child(series, "bubbleSize").is_none().then_some(true);
            for reference in &mut result[start..] {
                reference.series_name = Some(owner.name.clone());
                reference.implicit_size = implicit_size;
            }
        }
    }
    Ok(result)
}
