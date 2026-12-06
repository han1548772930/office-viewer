//! Restore authored links when the worksheet still carries the expected cell text.

use std::collections::BTreeMap;
use std::io::{BufReader, Cursor, Read};

use office_io_common::conditional_format_xml::{self, Element, XmlSelectionLimits};
use office_io_common::sheet_rich_links::{self, CellLinks, LinkSpan};
use zip::ZipArchive;

use crate::model::{CellPayload, RichTextRunPayload, SheetPayload};
use crate::xlsx_parts;

#[path = "sheet_font_marks.rs"]
mod font_marks;

pub(crate) fn restore_font_marks(bytes: &[u8], sheets: &mut [SheetPayload]) -> Result<(), String> {
    font_marks::restore(bytes, sheets)
}

const MAX_WORKSHEET_BYTES: u64 = 512 * 1024 * 1024;

#[derive(Default)]
struct NativeLink {
    location: Option<String>,
    tooltip: Option<String>,
}

#[derive(Default)]
struct SheetLinks {
    authored: BTreeMap<(u32, u16), CellLinks>,
    native: BTreeMap<(u32, u16), NativeLink>,
    model_errors: usize,
}

pub(crate) fn restore(bytes: &[u8], sheets: &mut [SheetPayload]) -> Result<Vec<String>, String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let mut warnings = Vec::new();
    for part in xlsx_parts::worksheet_parts(&mut archive)? {
        let Some(sheet) = sheets.iter_mut().find(|sheet| sheet.name == part.name) else { continue; };
        let entry = archive.by_name(&part.path).map_err(|error| error.to_string())?;
        if entry.size() > MAX_WORKSHEET_BYTES {
            warnings.push(format!("{}: rich hyperlink scanner exceeded its worksheet byte limit", part.name));
            continue;
        }
        let selected = conditional_format_xml::extract(
            BufReader::new(entry.take(MAX_WORKSHEET_BYTES + 1)), XmlSelectionLimits::default(),
            |path, element| {
                if path.len() != 3 || !path[0].is_main("worksheet") { return Ok(false); }
                Ok(path[1].is_main("hyperlinks") && path[2].is_main("hyperlink")
                    || path[1].is_main("extLst") && path[2].is_main("ext")
                        && element.attribute_ns("", "uri") == Some(sheet_rich_links::EXTENSION_URI))
            },
        );
        match selected {
            Ok(selection) => warnings.extend(restore_sheet(sheet, &selection.fragments)),
            Err(error) => warnings.push(format!("{}: could not restore worksheet rich hyperlinks: {error}", part.name)),
        }
    }
    Ok(warnings)
}

fn read_links(fragments: &[Element]) -> SheetLinks {
    let mut links = SheetLinks::default();
    for element in fragments.iter().filter(|element| element.is_main("hyperlink")) {
        let Some(reference) = element.attribute_ns("", "ref") else { continue; };
        let anchor = reference.split(':').next().unwrap_or_default().replace('$', "");
        let Some(address) = cell_address(&anchor) else { continue; };
        links.native.entry(address).or_insert_with(|| NativeLink {
            location: element.attribute_ns("", "location").map(|location| format!("#{location}")),
            tooltip: element.attribute_ns("", "tooltip").filter(|value| value.encode_utf16().count() <= 255).map(str::to_owned),
        });
    }
    let mut extensions = fragments.iter().filter(|element| element.is_main("ext"));
    let Some(extension) = extensions.next() else { return links; };
    let model = extension.children.first().filter(|child| extension.children.len() == 1
        && child.is(sheet_rich_links::NAMESPACE, "richLinks") && child.attribute_ns("", "version") == Some("1")
        && child.children.is_empty() && child.text.len() < sheet_rich_links::MAX_PROJECTION_BYTES);
    let authored = model.filter(|_| extensions.next().is_none())
        .and_then(|model| serde_json::from_str::<Vec<CellLinks>>(&model.text).ok());
    if let Some(authored) = authored {
        for link in authored {
            let Some(address) = cell_address(&link.reference) else { links.model_errors += 1; continue; };
            if links.authored.insert(address, link).is_some() {
                // Duplicate definitions make the authored interpretation ambiguous.
                links.authored.clear();
                links.model_errors += 1;
                break;
            }
        }
    } else { links.model_errors += 1; }
    links
}

fn restore_sheet(sheet: &mut SheetPayload, fragments: &[Element]) -> Vec<String> {
    let mut links = read_links(fragments);
    let mut promoted = std::collections::BTreeSet::new();
    for cell in &mut sheet.cells {
        let address = (cell.row, cell.col);
        let native = links.native.remove(&address);
        if let Some(location) = native.as_ref().and_then(|link| link.location.as_ref()) {
            cell.hyperlink = Some(location.clone());
        }
        if let Some(tooltip) = native.as_ref().and_then(|link| link.tooltip.as_deref()) {
            if cell.hyperlink.is_some() { cell.hyperlink_tooltip = Some(tooltip.to_owned()); }
        }
        let Some(saved) = links.authored.remove(&address) else { continue; };
        let native_target = native.as_ref().and_then(|link| link.location.as_deref()).or(cell.hyperlink.as_deref());
        let Some(runs) = restore_runs(cell, &saved, native_target) else { links.model_errors += 1; continue; };
        cell.rich_text = runs;
        if saved.promoted {
            if let Some(tooltip) = native.and_then(|link| link.tooltip) {
                for run in &mut cell.rich_text { run.hyperlink_tooltip = Some(tooltip.clone()); }
            }
            cell.hyperlink = None;
            cell.hyperlink_tooltip = None;
            promoted.insert(address);
        }
    }
    sheet.hyperlinks.retain(|link| !promoted.contains(&(link.row, link.col)));
    let skipped = links.model_errors + links.authored.len();
    if skipped > 0 {
        vec![format!("{}: ignored {skipped} stale or invalid XLSX rich hyperlink records", sheet.name)]
    } else { Vec::new() }
}

fn restore_runs(cell: &CellPayload, saved: &CellLinks, native_target: Option<&str>) -> Option<Vec<RichTextRunPayload>> {
    let value = cell.value.as_str()?;
    if cell.formula.is_some() || saved.native_target.as_deref() != native_target || saved.spans.is_empty()
        || sheet_rich_links::text_fingerprint(value) != saved.text_hash
        || value.len() > 4 * 32_767 || (!cell.rich_text.is_empty()
            && !cell.rich_text.iter().flat_map(|run| run.text.bytes()).eq(value.bytes())) { return None; }

    let mut offsets = Vec::new();
    for (index, character) in value.char_indices() {
        offsets.push(Some(index));
        if character.len_utf16() == 2 { offsets.push(None); }
    }
    offsets.push(Some(value.len()));
    let length = offsets.len() - 1;
    if length > 32_767 || (saved.promoted && !(saved.spans.len() == 1 && saved.spans[0].end == length
        && saved.spans[0].start == 0 && native_target == Some(saved.spans[0].target.as_str()))) { return None; }
    let mut previous = 0;
    for span in &saved.spans {
        if span.start < previous || span.start >= span.end || span.end > length || offsets[span.start].is_none()
            || offsets[span.end].is_none() || !span.has_valid_metadata() { return None; }
        previous = span.end;
    }
    let fallback_font = cell.style.as_ref().and_then(|style| style.font.clone()).unwrap_or_default();
    let mut runs = Vec::new();
    let mut start = 0;
    let mut span_index = 0;
    let native_runs = cell.rich_text.iter().map(|run| (run.text.as_str(), &run.font));
    for (text, font) in native_runs.chain(cell.rich_text.is_empty().then_some((value, &fallback_font))) {
        let end = start + text.encode_utf16().count();
        if start == end { runs.push(new_run(String::new(), font, None)); }
        while start < end {
            while saved.spans.get(span_index).is_some_and(|span| span.end <= start) { span_index += 1; }
            let next = saved.spans.get(span_index);
            let link = next.filter(|span| span.start <= start);
            let stop = end.min(link.map_or_else(|| next.map_or(end, |span| span.start), |span| span.end));
            let from = offsets[start]?;
            let to = offsets[stop]?;
            let text = value.get(from..to)?.to_owned();
            runs.push(new_run(text, font, link));
            start = stop;
        }
    }
    Some(runs)
}

fn new_run(text: String, font: &crate::model::FontPayload, link: Option<&LinkSpan>) -> RichTextRunPayload {
    RichTextRunPayload {
        text,
        font: font.clone(),
        hyperlink: link.map(|span| span.target.clone()),
        hyperlink_id: link.and_then(|span| span.id.clone()),
        hyperlink_tooltip: link.and_then(|span| span.tooltip.clone()),
    }
}

fn cell_address(reference: &str) -> Option<(u32, u16)> {
    let (row, col) = crate::parser::parse_cell_address(reference)?;
    (row < 1_048_576 && col < 16_384).then_some((row, col))
}
