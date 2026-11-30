use serde_json::Value;

use office_io_common::sheet_rich_links::{self, CellLinks, LinkSpan};

use super::CellInput;
use crate::{ExportError, ExportWarning, xml};

pub(super) struct NativeCellLink {
    pub(super) reference: String,
    pub(super) target: String,
    pub(super) tooltip: Option<String>,
}

pub(super) fn prepare(
    cells: &[CellInput], sheet_name: &str, sheet_ids: &[String], sheet_names: &[String],
    warnings: &mut Vec<ExportWarning>,
) -> Result<(Vec<NativeCellLink>, String), ExportError> {
    let mut native_links = Vec::new();
    let mut rich_links = Vec::new();
    let mut limited_cells = 0;
    for cell in cells {
        let (Some(row), Some(col)) = (cell.row, cell.col) else { continue; };
        let reference = super::cell_ref(row, col);
        let native = cell.hyperlink.as_ref().map(|target| NativeCellLink {
            reference: reference.clone(), target: target.clone(),
            tooltip: cell.metadata.as_ref().and_then(|metadata| metadata.get("hyperlinkTooltip"))
                .and_then(Value::as_str).map(str::to_owned),
        });
        if cell.formula.as_deref().is_some_and(|formula| !formula.is_empty())
            || !cell.rich_text.iter().any(|run| run.get("hyperlink").and_then(Value::as_str).is_some()) {
            native_links.extend(native);
            continue;
        }
        let mut text = String::new();
        let mut offset = 0;
        let mut spans: Vec<LinkSpan> = Vec::new();
        for run in &cell.rich_text {
            let Some(value) = run.get("text").and_then(Value::as_str) else { continue; };
            if value.is_empty() { continue; }
            let start = offset;
            text.push_str(value);
            offset += value.encode_utf16().count();
            let Some(target) = run.get("hyperlink").and_then(Value::as_str) else { continue; };
            let target = if target.starts_with('#') {
                let location = super::hyperlink_location(target, sheet_ids, sheet_names).ok_or_else(|| {
                    ExportError::invalid(format!("{sheet_name}!{reference}: unknown internal rich text hyperlink target"))
                })?;
                format!("#{location}")
            } else { target.to_owned() };
            let id = run.get("hyperlinkId").and_then(Value::as_str).map(str::to_owned);
            let tooltip = run.get("hyperlinkTooltip").and_then(Value::as_str).map(str::to_owned);
            let span = LinkSpan::new(start, offset, target, id, tooltip);
            if !span.has_valid_metadata() {
                return Err(ExportError::invalid(format!("{sheet_name}!{reference}: invalid rich text hyperlink metadata")));
            }
            if let Some(previous) = spans.last_mut().filter(|prior| prior.end == start && prior.same_link(&span)) {
                previous.end = offset;
            } else { spans.push(span); }
        }
        if spans.is_empty() { native_links.extend(native); continue; }
        if offset > 32_767 || cell.value.as_ref().and_then(Value::as_str) != Some(text.as_str()) {
            return Err(ExportError::invalid(format!("{sheet_name}!{reference}: rich hyperlink offsets must describe the current string value")));
        }
        let uniform = spans.first().filter(|span| spans.len() == 1 && span.start == 0 && span.end == offset);
        let promoted = native.is_none() && uniform.is_some();
        let native_target = if let Some(link) = &native {
            super::hyperlink_location(&link.target, sheet_ids, sheet_names).map(|location| format!("#{location}")).or_else(|| Some(link.target.clone()))
        } else { uniform.map(|span| span.target.clone()) };
        if let Some(link) = native { native_links.push(link); }
        else if let Some(link) = uniform {
            native_links.push(NativeCellLink { reference: reference.clone(), target: link.target.clone(), tooltip: link.tooltip.clone() });
        } else { limited_cells += 1; }
        rich_links.push(CellLinks::new(reference, &text, native_target, promoted, spans));
    }
    if limited_cells > 0 {
        warnings.push(ExportWarning::new("RICH_CELL_HYPERLINK_PROJECTION", format!(
            "{sheet_name}: {limited_cells} cell(s) retain text range hyperlinks in the worksheet extension. Standard XLSX supports a cell-level target."
        )));
    }
    if rich_links.is_empty() { return Ok((native_links, String::new())); }
    let data = serde_json::to_string(&rich_links).map_err(|error| ExportError::invalid(error.to_string()))?;
    let escaped = xml::escape(&data);
    if escaped.len() >= sheet_rich_links::MAX_PROJECTION_BYTES - 1024 {
        return Err(ExportError::invalid("Worksheet rich hyperlink metadata exceeds the XLSX budget"));
    }
    let extension = format!("<ext uri=\"{}\"><ov:richLinks xmlns:ov=\"{}\" version=\"1\">{escaped}</ov:richLinks></ext>",
        sheet_rich_links::EXTENSION_URI, sheet_rich_links::NAMESPACE);
    Ok((native_links, extension))
}
