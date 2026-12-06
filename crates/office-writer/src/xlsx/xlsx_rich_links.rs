use serde_json::Value;

use office_io_common::sheet_rich_links::{self, CellLinks, LinkSpan};

use super::{CellInput, WorkbookInput};
use crate::{ExportError, ExportWarning, xml};

pub(super) struct NativeCellLink {
    pub(super) reference: String,
    pub(super) target: String,
    pub(super) tooltip: Option<String>,
}

pub(super) fn prepare(
    cells: &[CellInput], workbook: &WorkbookInput, sheet_index: usize, sheet_names: &[String],
    warnings: &mut Vec<ExportWarning>,
) -> Result<(Vec<NativeCellLink>, String), ExportError> {
    let sheet_name = &workbook.sheets[sheet_index].name;
    let mut native_links = Vec::new();
    let mut rich_links = Vec::new();
    let mut limited_cells = 0;
    for cell in cells {
        let (Some(row), Some(col)) = (cell.row, cell.col) else { continue; };
        let reference = super::cell_ref(row, col);
        let native = cell.hyperlink.as_ref().and_then(|target| project_target(target, workbook, sheet_index, sheet_names)).map(|target| NativeCellLink {
            reference: reference.clone(), target,
            tooltip: cell.metadata.as_ref().and_then(|metadata| metadata.get("hyperlinkTooltip"))
                .and_then(Value::as_str).map(str::to_owned),
        });
        let standalone_link = cell.hyperlink.as_ref().filter(|_| native.is_none());
        let synthetic = standalone_link.and_then(|target| cell.value.as_ref().and_then(Value::as_str)
            .map(|text| vec![serde_json::json!({ "text": text, "hyperlink": target,
                "hyperlinkTooltip": cell.metadata.as_ref().and_then(|value| value.get("hyperlinkTooltip")) })]));
        let runs = synthetic.as_deref().unwrap_or(&cell.rich_text);
        if cell.formula.as_deref().is_some_and(|formula| !formula.is_empty())
            || !runs.iter().any(|run| run.get("hyperlink").and_then(Value::as_str).is_some()) {
            native_links.extend(native);
            continue;
        }
        let mut text = String::new();
        let mut offset = 0;
        let mut spans: Vec<LinkSpan> = Vec::new();
        for run in runs {
            let Some(value) = run.get("text").and_then(Value::as_str) else { continue; };
            if value.is_empty() { continue; }
            let start = offset;
            text.push_str(value);
            offset += value.encode_utf16().count();
            let Some(target) = run.get("hyperlink").and_then(Value::as_str) else { continue; };
            let target = project_target(target, workbook, sheet_index, sheet_names).unwrap_or_else(|| target.to_owned());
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
        let uniform = spans.first().filter(|span| spans.len() == 1 && span.start == 0 && span.end == offset
            && project_target(&span.target, workbook, sheet_index, sheet_names).is_some());
        let promoted = native.is_none() && uniform.is_some();
        let native_target = if let Some(link) = &native {
            Some(link.target.clone())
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

/// A runtime unit ID has no native file target. Preserve that author link in
/// the guarded extension instead of emitting a broken SpreadsheetML location.
fn project_target(target: &str, workbook: &WorkbookInput, sheet_index: usize, safe_names: &[String]) -> Option<String> {
    let Some(query) = target.strip_prefix('#') else { return Some(target.to_owned()); };
    let mut name_id = None;
    for (key, value) in query.split('&').filter_map(|part| part.split_once('=')) {
        let value = super::decode_query_component(value)?;
        if key == "unitid" && !value.is_empty() { return None; }
        if key == "rangeid" { name_id = Some(value); }
    }
    if let Some(id) = name_id {
        let owners = std::iter::once((workbook.metadata.as_ref(), None))
            .chain(workbook.sheets.iter().enumerate().map(|(index, sheet)| (sheet.metadata.as_ref(), Some(index))));
        for (metadata, owner) in owners {
            for key in ["definedNames", "localDefinedNames"] {
                let Some(records) = metadata.and_then(|value| value.get(key)).and_then(Value::as_array) else { continue; };
                for record in records {
                    let Some(map) = record.as_object() else { continue; };
                    let Some(name) = map.get("name").and_then(Value::as_str) else { continue; };
                    if map.get("id").and_then(Value::as_str) != Some(id.as_str()) && !name.eq_ignore_ascii_case(&id) { continue; }
                    let scope = super::defined_names::read_scope(workbook, safe_names, map, owner, key == "localDefinedNames").ok()?;
                    return Some(if let Some(index) = scope {
                        format!("#'{}'!{name}", safe_names.get(index)?.replace('\'', "''"))
                    } else { format!("#{name}") });
                }
            }
        }
        return None;
    }
    let ids = workbook.sheets.iter().map(|sheet| sheet.id.clone()).collect::<Vec<_>>();
    let complete = if query.starts_with("gid=") && !query.split('&').any(|part| part.starts_with("range=")) {
        format!("{target}&range=A1")
    } else if query.starts_with("range=") {
        format!("#gid={}&{query}", workbook.sheets.get(sheet_index)?.id)
    } else { target.to_owned() };
    super::hyperlink_location(&complete, &ids, safe_names).map(|location| format!("#{location}"))
}
