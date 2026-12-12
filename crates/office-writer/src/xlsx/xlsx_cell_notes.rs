//! Native XLSX worksheet Notes: indexed authors and VML cell geometry.
//! Port reference: ONLYOFFICE XlsxComments.cpp and Worksheet/SheetData.cpp.

use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write;

use office_io_common::conditional_format_xml::Element;
use office_io_common::sheet_cell_notes::{self as notes, CellNote};

use office_io_common::pixels_to_points;
use super::dimensions::WorksheetAxisPlan;
use super::{MAIN_NS, SheetInput, WorkbookInput, cell_ref, format_number};
use crate::{ExportError, opc::Package};

const VML: &str = "urn:schemas-microsoft-com:vml";
const OFFICE: &str = "urn:schemas-microsoft-com:office:office";
const EXCEL: &str = "urn:schemas-microsoft-com:office:excel";
const TYPE_ID: &str = "_OfficeViewerNoteType202";

pub(super) fn validate(workbook: &WorkbookInput) -> Result<(), ExportError> {
    let mut total = 0usize;
    let mut bytes = 0usize;
    for sheet in &workbook.sheets {
        total = total.saturating_add(sheet.cell_notes.len());
        let mut occupied = BTreeSet::new();
        for note in &sheet.cell_notes {
            if !notes::valid_cell(note.row, note.col) || !occupied.insert((note.row, note.col))
                || note.anchor.as_ref().is_some_and(|anchor| !notes::valid_anchor(anchor))
            {
                return Err(ExportError::invalid("Worksheet notes contain a duplicate or invalid cell or VML anchor"));
            }
            bytes = bytes.saturating_add(note.author.len()).saturating_add(note.text.len())
                .saturating_add(note.native_text.as_ref().map_or(0, String::len));
        }
    }
    if total > notes::MAX_NOTE_COUNT || bytes > notes::MAX_NOTE_BYTES {
        return Err(ExportError::invalid("Worksheet notes exceed the workbook budget"));
    }
    Ok(())
}

fn ordered<'a>(records: &'a [CellNote], placeholders: &'a [CellNote]) -> Vec<&'a CellNote> {
    let mut sorted = records.iter().chain(placeholders).collect::<Vec<_>>();
    sorted.sort_unstable_by_key(|note| (note.row, note.col));
    sorted
}

pub(super) fn write_part(records: &[CellNote], placeholders: &[CellNote], index: usize, package: &mut Package, owner: &str) -> Result<(), ExportError> {
    if records.is_empty() && placeholders.is_empty() { return Ok(()); }
    let records = ordered(records, placeholders);
    let ids: BTreeMap<_, _> = placeholders.iter().filter_map(|note| note.author.strip_prefix("tc=").map(|id| ((note.row, note.col), id))).collect();
    let mut authors = BTreeMap::<&str, usize>::new();
    let mut xml = format!("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><comments xmlns=\"{MAIN_NS}\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:xr=\"http://schemas.microsoft.com/office/spreadsheetml/2014/revision\" mc:Ignorable=\"xr\"><authors>");
    for note in &records {
        let next = authors.len();
        if let std::collections::btree_map::Entry::Vacant(entry) = authors.entry(note.author.as_str()) {
            entry.insert(next);
            let _ = write!(xml, "<author>{}</author>", notes::encode_text(&note.author));
        }
    }
    xml.push_str("</authors><commentList>");
    for note in records {
        let _ = write!(xml, "<comment ref=\"{}\" authorId=\"{}\"", cell_ref(note.row, u32::from(note.col)), authors[note.author.as_str()]);
        if let Some(id) = ids.get(&(note.row, note.col)) { let _ = write!(xml, " xr:uid=\"{}\"", notes::encode_text(id)); }
        let _ = write!(xml, ">{}</comment>", notes::note_text_xml(note));
        if xml.len() > 16 * 1024 * 1024 { return Err(ExportError::invalid("XLSX compatibility comments XML exceeds the part budget")); }
    }
    xml.push_str("</commentList></comments>");
    let name = format!("comments{}.xml", index + 1);
    package.add_xml(&format!("xl/{name}"), "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml", xml)?;
    package.add_relationship(Some(owner), "rIdCellNotes", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments", &format!("../{name}"), false)
}

fn excel_value(name: &str, value: Option<String>) -> Element {
    let mut node = Element::prefixed(EXCEL, "x", name);
    if let Some(value) = value { node.set_text(value); }
    node
}

/// Integrate each sparse axis once. Entries store the prefix and visible size at
/// a transition. Filter, outline and manual hiding may cover the same cells.
struct NoteAxis(Vec<(u32, f64, f64)>);

impl NoteAxis {
    fn new(
        default_size: f64,
        runs: impl Iterator<Item = (u32, u32, f64)>,
        hidden: impl Iterator<Item = (u32, u32)>,
    ) -> Self {
        let mut changes = BTreeMap::<u32, (Option<f64>, i64)>::new();
        changes.insert(0, (Some(default_size), 0));
        for (start, end, size) in runs {
            changes.entry(start).or_default().0 = Some(size);
            changes.entry(end + 1).or_default().0 = Some(default_size);
        }
        for (start, end) in hidden {
            changes.entry(start).or_default().1 += 1;
            changes.entry(end.saturating_add(1)).or_default().1 -= 1;
        }
        let mut spans = Vec::with_capacity(changes.len());
        let (mut position, mut offset, mut size, mut depth) = (0, 0.0, default_size, 0);
        for (start, (next, delta)) in changes {
            if depth == 0 {
                offset += f64::from(start - position) * size;
            }
            position = start;
            depth += delta;
            size = next.unwrap_or(size);
            spans.push((start, offset, if depth == 0 { size } else { 0.0 }));
        }
        Self(spans)
    }

    fn end_marker(&self, start: u32, size: u32, limit: u32) -> (u32, u32) {
        let target = self.coordinate(start, size);
        let (mut low, mut high) = (start, limit);
        while low < high {
            let middle = low + (high - low) / 2;
            if self.coordinate(middle + 1, 0) <= target {
                low = middle + 1;
            } else {
                high = middle;
            }
        }
        let offset = (target - self.coordinate(low, 0)).round() as u32;
        if low == start && offset == 0 { (start, size) } else { (low, offset) }
    }

    fn coordinate(&self, index: u32, delta: u32) -> f64 {
        let position = self.0.partition_point(|span| span.0 <= index);
        let (start, prefix, size) = self.0[position - 1];
        prefix + f64::from(index - start) * size + f64::from(delta)
    }
}

fn note_style(anchor: [u32; 8], columns: &NoteAxis, rows: &NoteAxis, visible: bool) -> String {
    let left = columns.coordinate(anchor[0], anchor[1]);
    let top = rows.coordinate(anchor[2], anchor[3]);
    let width = columns.coordinate(anchor[4], anchor[5]) - left;
    let height = rows.coordinate(anchor[6], anchor[7]) - top;
    let visibility = if visible { "visible" } else { "hidden" };
    // A fully hidden span can collapse the two edges. Preserve the native
    // anchor while keeping the pre-existing point-size fallback for that axis.
    let points = |pixels: f64, fallback: f64| {
        format_number(if pixels.is_finite() && pixels > 0.0 { pixels_to_points(pixels) } else { fallback })
    };
    format!(
        "position:absolute;margin-left:{}pt;margin-top:{}pt;width:{}pt;height:{}pt;z-index:1;visibility:{visibility}",
        points(left, 0.0), points(top, 0.0), points(width, 144.0), points(height, 72.0),
    )
}

fn default_anchor(note: &CellNote, columns: &NoteAxis, rows: &NoteAxis) -> [u32; 8] {
    let left = (u32::from(note.col) + 1).min(16_383);
    let (right, dx) = columns.end_marker(left, 160, 16_383);
    let (bottom, dy) = rows.end_marker(note.row, 72, 1_048_575);
    [left, 0, note.row, 0, right, dx, bottom, dy]
}

/// Add the note shapes to the worksheet's single VML drawing. Native OLE
/// fallback shapes and their IDs must remain in the same legacyDrawing part.
pub(super) fn append_vml(
    input: &SheetInput,
    axes: &WorksheetAxisPlan,
    placeholders: &[CellNote],
    root: &mut Element,
    blocks: &mut BTreeSet<u32>,
    max_shape_id: u32,
) -> Result<(), ExportError> {
    let records = &input.cell_notes;
    let outline = super::outline::prepare(input)?;
    let rows = NoteAxis::new(
        axes.default_row_height,
        axes.note_axis_runs(false),
        input.row_hidden_spans.iter().filter(|span| span.value).map(|span| (span.start, span.end))
            .chain(super::auto_filter::hidden_rows(input).into_iter().map(|index| (index, index)))
            .chain(outline.hidden_ranges("row")),
    );
    let columns = NoteAxis::new(
        axes.default_column_width,
        axes.note_axis_runs(true),
        outline.hidden_ranges("column"),
    );
    if records.is_empty() && placeholders.is_empty() { return Ok(()); }
    let mut shape_type = Element::prefixed(VML, "v", "shapetype");
    shape_type.set_attr("id", TYPE_ID);
    shape_type.set_attr("coordsize", "21600,21600");
    shape_type.set_attr_ns(OFFICE, "o:spt", "202");
    shape_type.set_attr("path", "m,l,21600r21600,l21600,xe");
    let mut stroke = Element::prefixed(VML, "v", "stroke");
    stroke.set_attr("joinstyle", "miter");
    shape_type.push(stroke);
    let mut path = Element::prefixed(VML, "v", "path");
    path.set_attr("gradientshapeok", "t");
    path.set_attr_ns(OFFICE, "o:connecttype", "rect");
    shape_type.push(path);
    root.push(shape_type);
    let mut shape_id = max_shape_id.max(1024);
    for note in ordered(records, placeholders) {
        shape_id = shape_id.checked_add(1).ok_or_else(|| ExportError::invalid("Worksheet note VML IDs overflow"))?;
        blocks.insert(shape_id / 1024);
        let mut shape = Element::prefixed(VML, "v", "shape");
        shape.set_attr("id", format!("_x0000_s{shape_id}"));
        shape.set_attr("type", format!("#{TYPE_ID}"));
        let anchor = note.anchor.unwrap_or_else(|| default_anchor(note, &columns, &rows));
        shape.set_attr("style", note_style(anchor, &columns, &rows, note.visible));
        shape.set_attr("fillcolor", "#ffffe1");
        let mut fill = Element::prefixed(VML, "v", "fill");
        fill.set_attr("color2", "#ffffe1");
        shape.push(fill);
        let mut shadow = Element::prefixed(VML, "v", "shadow");
        shadow.set_attr("on", "t");
        shadow.set_attr("color", "black");
        shadow.set_attr("obscured", "t");
        shape.push(shadow);
        let mut text_box = Element::prefixed(VML, "v", "textbox");
        text_box.set_attr("style", "mso-direction-alt:auto");
        text_box.push(Element::new("", "div"));
        shape.push(text_box);
        let mut data = Element::prefixed(EXCEL, "x", "ClientData");
        data.set_attr("ObjectType", "Note");
        data.push(excel_value("MoveWithCells", None));
        data.push(excel_value("SizeWithCells", None));
        data.push(excel_value("Anchor", Some(anchor.iter().map(u32::to_string).collect::<Vec<_>>().join(", "))));
        data.push(excel_value("AutoFill", Some("False".into())));
        data.push(excel_value("Row", Some(note.row.to_string())));
        data.push(excel_value("Column", Some(note.col.to_string())));
        if note.visible { data.push(excel_value("Visible", None)); }
        shape.push(data);
        root.push(shape);
    }
    Ok(())
}

#[cfg(test)]
mod note_geometry_tests {
    use super::NoteAxis;
    use super::note_style;

    #[test]
    fn package_keeps_default_and_resized_native_note_geometry_together() {
        use std::io::Cursor;
        use std::io::Read;

        let snapshot = serde_json::json!({
            "kind": "workbook", "activeSheetId": "data",
            "sheets": [{"id": "data", "name": "Data", "cells": {},
                "defaultColumnWidth": 80, "defaultRowHeight": 24,
                "cellNotes": [
                    {"row": 0, "col": 0, "author": "A", "visible": false, "text": "default"},
                    {"row": 1, "col": 1, "author": "B", "visible": true, "text": "resized",
                     "anchor": [2, 4, 1, 2, 5, 8, 5, 6]}
                ]
            }]
        });
        let (bytes, _) = crate::export_xlsx_bytes(&snapshot.to_string()).expect("write notes");
        let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).expect("XLSX container");
        let mut xml = String::new();
        archive.by_name("xl/drawings/oleLegacy1.vml").expect("native VML")
            .read_to_string(&mut xml).expect("read VML");
        assert!(xml.contains("1, 0, 0, 0, 3, 0, 3, 0"));
        assert!(xml.contains("width:120pt;height:54pt"));
        assert!(xml.contains("2, 4, 1, 2, 5, 8, 5, 6"));
        assert!(xml.contains("width:183pt;height:75pt"));
    }

    #[test]
    fn resized_geometry_matches_vml_point_style_across_hidden_ranges() {
        let columns = NoteAxis::new(80.0, [(1, 1, 48.0), (2, 2, 64.0)].into_iter(), [(2, 2)].into_iter());
        let rows = NoteAxis::new(20.0, [(0, 4, 24.0)].into_iter(), [(1, 2), (2, 3)].into_iter());
        let style = note_style([1, 8, 0, 4, 4, 8, 5, 4], &columns, &rows, true);
        assert!(style.contains("margin-left:66pt;margin-top:3pt;width:96pt;height:36pt"));
        assert!(style.ends_with("visibility:visible"));
    }

    #[test]
    fn terminal_cell_offsets_preserve_size_without_expanding_the_entire_axis() {
        let axis = NoteAxis::new(20.0, std::iter::empty(), std::iter::empty());
        let style = note_style([16383, 0, 1048575, 0, 16383, 160, 1048575, 72], &axis, &axis, false);
        assert!(style.contains("width:120pt;height:54pt"));
        assert!(style.ends_with("visibility:hidden"));
    }
}
