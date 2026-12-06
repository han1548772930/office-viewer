//! Modern independent flows use native layout-table cells rather than Word's
//! section columns (which continue one story). Every child remains native text,
//! an actual table or an image written by the existing resource-aware writers.
use serde_json::{Value, json};

use super::super::get;
use crate::ExportError;

pub(super) fn number(
    value: &Value,
    key: &str,
    default: f64,
    low: f64,
    high: f64,
) -> Result<f64, ExportError> {
    match value.get(key) {
        None => Ok(default),
        Some(value) => value
            .as_f64()
            .filter(|value| value.is_finite() && *value >= low && *value <= high)
            .ok_or_else(|| {
                ExportError::invalid(format!(
                    "DOCX_STRUCTURE_VALUE: {key} is outside its finite measurement range"
                ))
            }),
    }
}

fn borders(width: f64, color: &str, style: &str) -> Value {
    json!({"top":{"width":width,"color":color,"style":style},"right":{"width":width,"color":color,"style":style},
      "bottom":{"width":width,"color":color,"style":style},"left":{"width":width,"color":color,"style":style},
      "insideHorizontal":{"width":0,"color":color,"style":"solid"},"insideVertical":{"width":0,"color":color,"style":"solid"}})
}

pub(super) struct ColumnLayout {
    pub widths: Vec<f64>,
    pub gap: f64,
    pub stacked: bool,
    pub padding: f64,
    pub min_height: f64,
}
/// Match the fixed source's minimum-constrained proportional allocation.
/// SHRINK preserves minima even when that produces visible horizontal overflow.
pub(super) fn column_layout(config: &Value, available: f64) -> Result<ColumnLayout, ExportError> {
    let columns = get(config, "columns")
        .as_array()
        .ok_or_else(|| super::error("column contents are missing"))?;
    if get(config, "version").as_u64() != Some(1)
        || !(2..=5).contains(&columns.len())
        || !matches!(get(config, "layout").as_str(), Some("fixed" | "auto"))
        || !matches!(get(config, "responsive").as_str(), Some("stack" | "shrink"))
    {
        return Err(super::error("invalid independent-column contract"));
    }
    let gap = number(config, "gap", 20.0, 0.0, 4096.0)?;
    let padding = number(config, "horizontalPadding", 8.0, 0.0, 4096.0)?;
    let min_height = number(config, "minHeight", 72.0, 0.0, 1e6)?;
    let ratios = columns
        .iter()
        .map(|column| number(column, "widthRatio", 1.0, f64::MIN_POSITIVE, 1e12))
        .collect::<Result<Vec<_>, _>>()?;
    let total: f64 = ratios.iter().sum();
    let minima = columns
        .iter()
        .map(|column| number(column, "minWidth", 0.0, 0.0, 1e6))
        .collect::<Result<Vec<_>, _>>()?;
    let stacked = get(config, "responsive").as_str() == Some("stack")
        && minima.iter().sum::<f64>() + gap * (columns.len() - 1) as f64 > available;
    let widths = if stacked {
        vec![available; columns.len()]
    } else {
        let content = (available - gap * (columns.len() - 1) as f64).max(0.0);
        let mut widths = ratios
            .iter()
            .zip(&minima)
            .map(|(ratio, minimum)| (content * ratio / total).max(*minimum))
            .collect::<Vec<_>>();
        let overflow = (widths.iter().sum::<f64>() - content).max(0.0);
        let flexible = widths
            .iter()
            .zip(&minima)
            .map(|(width, minimum)| (width - minimum).max(0.0))
            .collect::<Vec<_>>();
        let capacity = flexible.iter().sum::<f64>();
        let applied = overflow.min(capacity);
        if applied > 0.0 && capacity > 0.0 {
            for (width, flexible) in widths.iter_mut().zip(flexible) {
                *width -= applied * flexible / capacity;
            }
        }
        widths
    };
    Ok(ColumnLayout {
        widths,
        gap,
        stacked,
        padding,
        min_height,
    })
}

pub(super) fn table(block: &Value, available: f64, sizes: &[usize]) -> Result<Value, ExportError> {
    let kind = get(block, "type").as_str().unwrap_or_default();
    let mut style = json!({"layout":"fixed","align":"left","indent":0,"borders":borders(0.0,"#8796aa","solid"),
      "cellMargin":{"top":0,"right":0,"bottom":0,"left":0}});
    let mut widths = vec![available];
    let mut margins = vec![json!({"top":8,"right":12,"bottom":8,"left":12})];
    let mut row_height = None;
    let mut stacked = false;
    let mut stack_gap = 0.0;
    if kind == "columns" {
        let layout = column_layout(get(block, "columns"), available)?;
        let count = layout.widths.len();
        row_height = Some(layout.min_height);
        stacked = layout.stacked;
        stack_gap = layout.gap;
        widths = if stacked {
            vec![available]
        } else {
            layout
                .widths
                .iter()
                .enumerate()
                .map(|(index, width)| {
                    width.max(1.0 / 15.0)
                        + layout.gap / 2.0
                            * (usize::from(index > 0) + usize::from(index + 1 < count)) as f64
                })
                .collect()
        };
        margins = layout
            .widths
            .iter()
            .enumerate()
            .map(|(index, width)| {
                let padding = layout.padding.min((width - 1.0).max(0.0) / 2.0);
                json!({"top":0,"bottom":if stacked&&index+1<count{layout.gap}else{0.0},
                "left":padding+if !stacked&&index>0{layout.gap/2.0}else{0.0},
                "right":padding+if !stacked&&index+1<count{layout.gap/2.0}else{0.0}})
            })
            .collect();
    } else if kind == "quote" {
        let color = get(get(get(block, "metadata"), "quoteStyle"), "lineColor")
            .as_str()
            .unwrap_or("#8796aa");
        style["borders"]["left"] = json!({"width":3,"color":color,"style":"solid"});
        let scale = ((available - 1.0).max(0.0) / 30.0).min(1.0);
        margins = vec![json!({"top":8,"bottom":8,"left":18.0*scale,"right":12.0*scale})];
    } else if kind == "callout" {
        let config = get(block, "callout");
        let fill = get(config, "backgroundColor").as_str().ok_or_else(|| {
            ExportError::invalid("DOCX_STRUCTURE_CALLOUT: background color is missing")
        })?;
        let color = get(config, "borderColor").as_str().ok_or_else(|| {
            ExportError::invalid("DOCX_STRUCTURE_CALLOUT: border color is missing")
        })?;
        let width = number(config, "borderWidth", 1.0, 0.0, 4096.0)?;
        let opacity = number(config, "borderOpacity", 1.0, 0.0, 1.0)?;
        let border_style = match get(config, "borderStyle").as_str() {
            Some("solid") => "solid",
            Some("dotted") => "dot",
            Some("dashed") => "dash",
            _ => {
                return Err(ExportError::invalid(
                    "DOCX_STRUCTURE_CALLOUT: border style is invalid",
                ));
            }
        };
        let (rgb, alpha) =
            office_io_common::chart_color::rgba(color).map_err(ExportError::invalid)?;
        let border_color = format!("rgba({},{},{},{})", rgb[0], rgb[1], rgb[2], alpha * opacity);
        style["fill"] = json!(fill);
        style["borders"] = borders(width, &border_color, border_style);
        let top = number(config, "paddingTop", 12.0, 0.0, 4096.0)?;
        let right = number(config, "paddingRight", 12.0, 0.0, 4096.0)?;
        let bottom = number(config, "paddingBottom", 12.0, 0.0, 4096.0)?;
        let left = number(config, "paddingLeft", 12.0, 0.0, 4096.0)?;
        if get(config, "showIcon").as_bool().ok_or_else(|| {
            ExportError::invalid("DOCX_STRUCTURE_CALLOUT: icon visibility must be boolean")
        })? {
            let icon = number(config, "iconSize", 18.0, 0.0, 4096.0)?
                + number(config, "iconGap", 10.0, 0.0, 4096.0)?
                + left;
            let scale = ((available - 1.0).max(0.0) / (icon + right).max(1.0)).min(1.0);
            let icon = (icon * scale).max(1.0 / 15.0);
            widths = vec![icon, (available - icon).max(1.0 / 15.0)];
            margins = vec![
                json!({"top":top,"right":0,"bottom":bottom,"left":left*scale}),
                json!({"top":top,"right":right*scale,"bottom":bottom,"left":0}),
            ];
        } else {
            let scale = ((available - 1.0).max(0.0) / (left + right).max(1.0)).min(1.0);
            margins =
                vec![json!({"top":top,"right":right*scale,"bottom":bottom,"left":left*scale})];
        }
    } else if kind == "code" {
        let code = get(block, "code");
        if !get(code, "language")
            .as_str()
            .is_some_and(|value| !value.is_empty() && value.len() <= 256)
            || get(code, "showLineNumbers").as_bool().is_none()
            || get(code, "wrap").as_bool().is_none()
        {
            return Err(ExportError::invalid(
                "DOCX_STRUCTURE_CODE: code language/line-number/wrap contract is invalid",
            ));
        }
        let tab = number(code, "tabSize", 4.0, 1.0, 16.0)?;
        if tab.fract() != 0.0 {
            return Err(ExportError::invalid(
                "DOCX_STRUCTURE_CODE: tab size must be an integer",
            ));
        }
        style["fill"] = json!("#f1f4f8");
        let bottom = if get(code, "wrap").as_bool() == Some(false) {
            24
        } else {
            8
        };
        if get(code, "showLineNumbers").as_bool() == Some(true) {
            let scale = ((available - 1.0).max(0.0) / 56.0).min(1.0);
            let gutter = (44.0 * scale).max(1.0 / 15.0);
            widths = vec![gutter, (available - gutter).max(1.0 / 15.0)];
            margins = vec![
                json!({"top":8,"right":8.0*scale,"bottom":bottom,"left":4.0*scale}),
                json!({"top":8,"right":12.0*scale,"bottom":bottom,"left":0}),
            ];
        } else {
            let scale = ((available - 1.0).max(0.0) / 24.0).min(1.0);
            margins = vec![json!({"top":8,"right":12.0*scale,"bottom":bottom,"left":12.0*scale})];
        }
    }
    if (!stacked && widths.len() != sizes.len()) || (stacked && margins.len() != sizes.len()) {
        return Err(super::error(
            "native column count differs from content ownership",
        ));
    }
    let cells = margins.iter().enumerate().map(|(index,margin)| json!({"columnIndex":if stacked{0}else{index},"rowSpan":1,"colSpan":1,"style":{"margin":margin,"verticalAlign":"top"},"blocks":[]})).collect::<Vec<_>>();
    if stacked {
        let count = cells.len();
        let rows=cells.into_iter().enumerate().map(|(index,cell)|json!({"height":row_height.unwrap_or(0.0)+if index+1<count{stack_gap}else{0.0},"heightRule":"atLeast","allowSplit":true,"cells":[cell]})).collect::<Vec<_>>();
        return Ok(
            json!({"columnWidths":widths,"headerRowCount":0,"titleRow":false,"style":style,"rows":rows}),
        );
    }
    let mut row = json!({"heightRule":"auto","allowSplit":true,"cells":cells});
    if let Some(height) = row_height {
        row["height"] = json!(height);
        row["heightRule"] = json!("atLeast");
    }
    Ok(
        json!({"columnWidths":widths,"headerRowCount":0,"titleRow":false,"style":style,"rows":[row]}),
    )
}

pub(super) fn presentation(table: &Value, host_width: f64) -> Value {
    json!({"columnWidths":get(table,"columnWidths"),"style":get(table,"style"),
      "hostWidth":host_width,"mode":if get(table,"rows").as_array().is_some_and(|rows|rows.len()>1){"stacked"}else{"horizontal"},
      "rows":get(table,"rows").as_array().map(|rows|rows.iter().map(|row|json!({"height":get(row,"height"),"heightRule":get(row,"heightRule")})).collect::<Vec<_>>()),
      "row":get(table,"rows").as_array().and_then(|rows|rows.first()).map(|row|json!({"height":get(row,"height"),"heightRule":get(row,"heightRule")})),
      "cells":get(table,"rows").as_array().map(|rows|rows.iter().flat_map(|row|get(row,"cells").as_array().into_iter().flatten()).map(|cell|get(cell,"style").clone()).collect::<Vec<_>>())})
}

pub(super) fn content_slots(
    table: &Value,
    kind: &str,
    count: usize,
) -> Result<Vec<(usize, usize)>, ExportError> {
    let rows = get(table, "rows")
        .as_array()
        .ok_or_else(|| super::error("native layout rows are missing"))?;
    if rows.len() == 1
        && get(&rows[0], "cells")
            .as_array()
            .is_some_and(|cells| cells.len() == count)
    {
        return Ok((0..count).map(|cell| (0, cell)).collect());
    }
    if kind == "columns"
        && rows.len() == count
        && rows.iter().all(|row| {
            get(row, "cells")
                .as_array()
                .is_some_and(|cells| cells.len() == 1)
        })
    {
        return Ok((0..count).map(|row| (row, 0)).collect());
    }
    Err(super::error(
        "native structure layout no longer matches its author content groups",
    ))
}
