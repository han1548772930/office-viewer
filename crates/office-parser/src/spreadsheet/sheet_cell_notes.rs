//! Read XLSX Notes via OPC relationships and pair VML data by cell address.
//! Port reference: ONLYOFFICE XlsxComments.cpp / CWorksheet::PrepareComments.

use std::collections::{BTreeMap, BTreeSet};
use std::io::Cursor;

use office_io_common::conditional_format_xml::{self as xml, Element};
use office_io_common::sheet_cell_notes::{self as notes, CellNote};
use zip::{ZipArchive, result::ZipError};

use crate::model::SheetPayload;
use crate::xlsx_parts as parts;

const EXCEL_VML: &str = "urn:schemas-microsoft-com:office:excel";
const MAX_PART_BYTES: u64 = 16 * 1024 * 1024;

pub(crate) fn address(value: &str) -> Option<(u32, u16)> {
    let split = value.find(|ch: char| ch.is_ascii_digit())?;
    let (column, row) = value.split_at(split);
    if column.is_empty() || column.len() > 3 || !column.bytes().all(|b| b.is_ascii_alphabetic()) {
        return None;
    }
    let col = column.bytes().fold(0u16, |value, ch| {
        value * 26 + u16::from(ch.to_ascii_uppercase() - b'A') + 1
    }) - 1;
    let row = row.parse::<u32>().ok()?.checked_sub(1)?;
    notes::valid_cell(row, col).then_some((row, col))
}

const REVISION: &str = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";

fn comments(root: &Element, remaining: usize, identities: &mut BTreeMap<(u32, u16), String>) -> Result<BTreeMap<(u32, u16), CellNote>, String> {
    if !root.is_main("comments") {
        return Err("XLSX note part does not contain a comments root".into());
    }
    let authors: Vec<String> = root
        .child("authors")
        .into_iter()
        .flat_map(|node| &node.children)
        .filter(|node| node.is_main("author"))
        .map(|node| notes::decode_text(&node.text))
        .collect();
    let mut output = BTreeMap::new();
    for node in root
        .child("commentList")
        .into_iter()
        .flat_map(|node| &node.children)
        .filter(|node| node.is_main("comment"))
    {
        if output.len() >= remaining {
            return Err("XLSX note count exceeds the workbook limit".into());
        }
        let (row, col) = node
            .attribute_ns("", "ref")
            .and_then(address)
            .ok_or("Invalid XLSX note cell reference")?;
        let author = node
            .attribute_ns("", "authorId")
            .and_then(|value| value.parse::<usize>().ok())
            .and_then(|index| authors.get(index))
            .ok_or("Invalid XLSX note author index")?
            .clone();
        if let Some(uid) = node.attribute_ns(REVISION, "uid")
            .and_then(office_io_common::sheet_cell_threads::normalize_id)
        {
            identities.insert((row, col), uid);
        }
        let text = node.child("text");
        let native_text = text
            .filter(|value| value.children.iter().any(|child| !child.is_main("t")))
            .map(|value| node.detached_child(value).render());
        let note = CellNote {
            row,
            col,
            author,
            text: text.map(notes::project_note_text).unwrap_or_default(),
            native_text,
            ..Default::default()
        };
        if output.insert((row, col), note).is_some() {
            return Err("Duplicate XLSX note for one cell".into());
        }
    }
    Ok(output)
}

fn vml_shape_visible(node: &Element) -> Option<bool> {
    if !node.is("urn:schemas-microsoft-com:vml", "shape") {
        return None;
    }
    node.attribute_ns("", "style")?.split(';').rev().find_map(|entry| {
        let (name, raw) = entry.split_once(':')?;
        if !name.trim().eq_ignore_ascii_case("visibility") {
            return None;
        }
        match raw.trim().to_ascii_lowercase().as_str() {
            "visible" => Some(true),
            "hidden" => Some(false),
            _ => None,
        }
    })
}

fn note_geometry(
    node: &Element,
    notes: &mut BTreeMap<(u32, u16), CellNote>,
    seen: &mut BTreeSet<(u32, u16)>,
) {
    visit_note_geometry(node, None, notes, seen);
}

fn visit_note_geometry(
    node: &Element,
    shape_visible: Option<bool>,
    notes: &mut BTreeMap<(u32, u16), CellNote>,
    seen: &mut BTreeSet<(u32, u16)>,
) {
    if node.is(EXCEL_VML, "ClientData") && node.attribute_ns("", "ObjectType") == Some("Note") {
        let child = |local| {
            node.children
                .iter()
                .find(|value| value.is(EXCEL_VML, local))
        };
        let row = child("Row").and_then(|value| value.text.trim().parse::<u32>().ok());
        let col = child("Column").and_then(|value| value.text.trim().parse::<u16>().ok());
        if let Some(cell) = row.zip(col)
            && let Some(note) = notes.get_mut(&cell)
            && seen.insert(cell)
        {
            note.visible = child("Visible").map_or(shape_visible.unwrap_or(false), |value| {
                matches!(
                    value.text.trim().to_ascii_lowercase().as_str(),
                    "" | "true" | "1" | "t"
                )
            });
            note.anchor = child("Anchor").and_then(|value| {
                let values = value
                    .text
                    .split(',')
                    .map(|field| field.trim().parse::<u32>())
                    .collect::<Result<Vec<_>, _>>()
                    .ok()?;
                let anchor: [u32; 8] = values.try_into().ok()?;
                notes::valid_anchor(&anchor).then_some(anchor)
            });
        }
    }
    // A shape owns only its direct ClientData. Never carry visibility across siblings.
    let visible = vml_shape_visible(node);
    for child in &node.children {
        visit_note_geometry(child, visible, notes, seen);
    }
}

fn read_part(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    path: &str,
    kind: &str,
    used: &mut usize,
) -> Result<Element, String> {
    let left = notes::MAX_NOTE_BYTES.saturating_sub(*used);
    let text = parts::required_xml_part_bounded(archive, path, MAX_PART_BYTES.min(left as u64))?;
    *used += text.len();
    xml::parse(&text).map_err(|cause| format!("XLSX {kind} part {path}: {cause}"))
}

pub(crate) fn restore(
    bytes: &[u8],
    sheets: &mut [SheetPayload],
) -> Result<Vec<office_io_common::sheet_cell_threads::Person>, String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let mut count = 0;
    let mut used = 0;
    let workbook = parts::workbook_parts(&mut archive)?;
    let mut thread_budget = crate::sheet_cell_threads::ThreadBudget::default();
    let people = crate::sheet_cell_threads::read_people(
        &mut archive,
        &workbook.workbook_path,
        &mut thread_budget,
    )?;
    for sheet_part in workbook.sheets {
        let Some(sheet) = sheets
            .iter_mut()
            .find(|sheet| sheet.name == sheet_part.name)
        else {
            continue;
        };
        let rel_path = parts::relationship_part_path(&sheet_part.path);
        match archive.by_name(&rel_path) {
            Ok(_) => {}
            Err(ZipError::FileNotFound) => continue,
            Err(error) => return Err(error.to_string()),
        }
        let rels = parts::relationships(&parts::required_xml_part(&mut archive, &rel_path)?)?;
        let mut relations = rels
            .iter()
            .filter(|rel| rel.kind == "comments" && !rel.external);
        let relation = relations.next();
        if relations.next().is_some() {
            return Err("Duplicate XLSX comments relationship".into());
        }
        let mut identities = BTreeMap::new();
        let mut records = if let Some(rel) = relation {
            let path = parts::resolve_target(&sheet_part.path, &rel.target)
                .ok_or("Invalid XLSX note package path")?;
            // A compatibility carrier belongs to a modern root and does not spend the legacy Note count.
            comments(
                &read_part(&mut archive, &path, "comments", &mut used)?,
                notes::MAX_NOTE_COUNT + office_io_common::sheet_cell_threads::MAX_MESSAGES,
                &mut identities,
            )?
        } else {
            BTreeMap::new()
        };
        sheet.cell_threads = crate::sheet_cell_threads::restore(
            &mut archive,
            &sheet_part.path,
            &rels,
            &people,
            relation.map(|_| &mut records),
            &identities,
            &mut thread_budget,
        )?;
        count += records.len();
        if count > notes::MAX_NOTE_COUNT {
            return Err("XLSX note count exceeds the workbook limit".into());
        }
        if !records.is_empty() {
            let mut seen = BTreeSet::new();
            for rel in rels
                .iter()
                .filter(|rel| rel.kind == "vmlDrawing" && !rel.external)
            {
                let path = parts::resolve_target(&sheet_part.path, &rel.target)
                    .ok_or("Invalid XLSX note VML package path")?;
                note_geometry(
                    &read_part(&mut archive, &path, "VML", &mut used)?,
                    &mut records,
                    &mut seen,
                );
                if seen.len() == records.len() {
                    break;
                }
            }
        }
        sheet.cell_notes = records.into_values().collect();
    }
    // Remove references only after all sheets have resolved their people.
    // An unused directory entry is workbook data, never a synthetic comment.
    Ok(crate::sheet_cell_threads::unreferenced_people(
        people,
        sheets.iter().flat_map(|sheet| &sheet.cell_threads),
    ))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn revision_uid_requires_the_native_namespace_and_a_valid_guid() {
        let root = xml::parse(&format!(r#"<comments xmlns="{}" xmlns:r="{REVISION}" xmlns:v="urn:vendor">
            <authors><author>Edited</author></authors><commentList>
            <comment ref="B3" authorId="0" r:uid="abcdefab-1234-4000-8000-000000000002"/>
            <comment ref="B4" authorId="0" v:uid="abcdefab-1234-4000-8000-000000000003"/>
            <comment ref="B5" authorId="0" r:uid="invalid"/></commentList></comments>"#, xml::MAIN_NAMESPACE)).unwrap();
        let mut identities = BTreeMap::new();
        let notes = comments(&root, 3, &mut identities).unwrap();
        assert_eq!(notes.len(), 3);
        assert_eq!(identities, BTreeMap::from([((2, 1), "{ABCDEFAB-1234-4000-8000-000000000002}".to_owned())]));
    }

    #[test]
    fn picks_the_native_note_shape_by_its_zero_based_address() {
        let comments_xml = "<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><authors><author>A&amp;B</author></authors><commentList><comment ref=\"XFD1048576\" authorId=\"0\"><text><r><rPr><b/></rPr><t>first</t></r><r><t xml:space=\"preserve\"> line</t></r></text></comment></commentList></comments>";
        let mut notes = comments(&xml::parse(comments_xml).expect("valid XLSX comments"), 1, &mut BTreeMap::new())
            .expect("one worksheet note");
        let shape = xml::parse("<xml xmlns:x=\"urn:schemas-microsoft-com:office:excel\"><x:ClientData ObjectType=\"Button\"><x:Row>1048575</x:Row><x:Column>16383</x:Column></x:ClientData><x:ClientData ObjectType=\"Note\"><x:Anchor>16380, 3, 1048574, 8, 16383, 28, 1048575, 18</x:Anchor><x:Row>1048575</x:Row><x:Column>16383</x:Column><x:Visible/></x:ClientData></xml>").expect("valid note shape");
        note_geometry(&shape, &mut notes, &mut BTreeSet::new());
        let note = notes.get(&(1_048_575, 16_383)).expect("last grid cell");
        assert_eq!(note.author, "A&B");
        assert_eq!(note.text, "first line");
        assert!(
            note.visible && note.anchor.is_some(),
            "the Note, not the form shape, supplies presentation state"
        );
        assert!(
            note.native_text
                .as_ref()
                .is_some_and(|text| text.contains("<b/>")),
            "rich runs are related to the note"
        );
    }
    #[test]
    fn vml_shape_visibility_is_local_and_explicit_client_state_wins() {
        let xml = r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">
          <v:shape style="visibility:hidden; VISIBILITY : Visible ;width:50pt">
            <x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData>
          </v:shape>
          <v:shape style="visibility:visible"><x:ClientData ObjectType="Note">
            <x:Visible>False</x:Visible><x:Row>1</x:Row><x:Column>0</x:Column>
          </x:ClientData></v:shape>
          <v:shape><x:ClientData ObjectType="Note"><x:Row>2</x:Row><x:Column>0</x:Column></x:ClientData></v:shape>
          <v:shape style="visibility:hidden"><x:ClientData ObjectType="Note">
            <x:Row>3</x:Row><x:Column>0</x:Column><x:Visible/>
          </x:ClientData></v:shape>
        </xml>"#;
        let mut notes = (0..4).map(|row| ((row, 0), CellNote { row, ..Default::default() })).collect();
        note_geometry(&xml::parse(xml).expect("VML"), &mut notes, &mut BTreeSet::new());
        assert_eq!(notes.values().map(|note| note.visible).collect::<Vec<_>>(), [true, false, false, true]);
    }
}
