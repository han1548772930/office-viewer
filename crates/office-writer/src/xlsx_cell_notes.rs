//! Native XLSX worksheet Notes: indexed authors and VML cell geometry.
//! Port reference: ONLYOFFICE XlsxComments.cpp and Worksheet/SheetData.cpp.

use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write;

use office_io_common::conditional_format_xml::Element;
use office_io_common::sheet_cell_notes::{self as notes, CellNote};

use super::{MAIN_NS, WorkbookInput, cell_ref};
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

fn default_anchor(note: &CellNote) -> [u32; 8] {
    let col = u32::from(note.col);
    let (left, right) = if col <= 16_379 { (col + 1, col + 4) } else { (col - 4, col - 1) };
    let (top, bottom) = if note.row <= 1_048_571 { (note.row, note.row + 4) } else { (note.row - 4, note.row) };
    [left, 15, top, 2, right, 15, bottom, 4]
}

/// Add the note shapes to the worksheet's single VML drawing. Native OLE
/// fallback shapes and their IDs must remain in the same legacyDrawing part.
pub(super) fn append_vml(records: &[CellNote], placeholders: &[CellNote], root: &mut Element, blocks: &mut BTreeSet<u32>, max_shape_id: u32) -> Result<(), ExportError> {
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
        let visibility = if note.visible { "visible" } else { "hidden" };
        shape.set_attr("style", format!("position:absolute;width:144pt;height:72pt;z-index:1;visibility:{visibility}"));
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
        data.push(excel_value("Anchor", Some(note.anchor.unwrap_or_else(|| default_anchor(note)).iter().map(u32::to_string).collect::<Vec<_>>().join(", "))));
        data.push(excel_value("AutoFill", Some("False".into())));
        data.push(excel_value("Row", Some(note.row.to_string())));
        data.push(excel_value("Column", Some(note.col.to_string())));
        if note.visible { data.push(excel_value("Visible", None)); }
        shape.push(data);
        root.push(shape);
    }
    Ok(())
}
