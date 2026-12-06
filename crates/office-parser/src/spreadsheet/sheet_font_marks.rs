//! Correct native rich font flags that rxls 0.1.4 reads by tag presence.
//! Original package bytes remain the source; only resolved payload flags change.

use std::collections::BTreeMap;
use std::io::{BufReader, Cursor, Read};
use office_io_common::conditional_format_xml::{self, Element, XmlSelectionLimits};
use zip::ZipArchive;
use crate::model::SheetPayload;
use crate::xlsx_parts;

const MAX_PART_BYTES: u64 = 512 * 1024 * 1024;
const MAX_PATCHES: usize = 1_048_576;

#[derive(Clone, Copy, Default)]
struct Marks { bold: Option<bool>, italic: Option<bool>, underline: Option<bool>, strike: Option<bool> }
impl Marks {
    fn has_false(self) -> bool {
        [self.bold, self.italic, self.underline, self.strike].contains(&Some(false))
    }
    fn apply(self, font: &mut crate::model::FontPayload) {
        if let Some(value) = self.bold { font.bold = value; }
        if let Some(value) = self.italic { font.italic = value; }
        if let Some(value) = self.underline { font.underline = value; }
        if let Some(value) = self.strike { font.strikethrough = value; }
    }
}
struct NativeRun { text: String, marks: Marks }

fn property(properties: &Element, name: &str) -> Result<Option<bool>, String> {
    let mut nodes = properties.children.iter().filter(|node| node.is_main(name));
    let Some(node) = nodes.next() else { return Ok(None); };
    if nodes.next().is_some() { return Err(format!("Duplicate native rich font {name} property")); }
    let value = match node.attribute_ns("", "val") {
        None | Some("1" | "true") => true,
        Some("0" | "false") => false,
        Some("none") if name == "u" => false,
        Some("single" | "double" | "singleAccounting" | "doubleAccounting") if name == "u" => true,
        Some(value) => return Err(format!("Invalid native rich font {name} value: {value}")),
    };
    Ok(Some(value))
}
fn native_run(run: &Element) -> Result<Option<NativeRun>, String> {
    let text = run.child("t").map(|node| node.text.clone()).unwrap_or_default();
    // The reader discards empty rich runs; keep exactly its retained run slots.
    if text.is_empty() { return Ok(None); }
    let mut properties = run.children.iter().filter(|node| node.is_main("rPr"));
    let marks = if let Some(properties_node) = properties.next() {
        if properties.next().is_some() { return Err("Duplicate native rich run properties".into()); }
        Marks { bold: property(properties_node, "b")?, italic: property(properties_node, "i")?,
            underline: property(properties_node, "u")?, strike: property(properties_node, "strike")? }
    } else { Marks::default() };
    Ok(Some(NativeRun { text, marks }))
}

fn shared_runs(archive: &mut ZipArchive<Cursor<&[u8]>>, workbook_path: &str) -> Result<BTreeMap<usize, Vec<NativeRun>>, String> {
    let relationships = xlsx_parts::relationships(&xlsx_parts::required_xml_part(archive,
        &xlsx_parts::relationship_part_path(workbook_path))?)?;
    let mut links = relationships.iter().filter(|link| link.kind == "sharedStrings");
    let shared_path = if let Some(link) = links.next() {
        if link.external || links.next().is_some() { return Err("Ambiguous native shared string relationship".into()); }
        xlsx_parts::resolve_target(workbook_path, &link.target).ok_or("Invalid native shared string target")?
    } else { xlsx_parts::resolve_target(workbook_path, "sharedStrings.xml").ok_or("Invalid native shared string path")? };
    let entry = match archive.by_name(&shared_path) {
        Ok(entry) => entry,
        Err(zip::result::ZipError::FileNotFound) => return Ok(BTreeMap::new()),
        Err(error) => return Err(error.to_string()),
    };
    if entry.size() > MAX_PART_BYTES { return Err("Native shared font source exceeds its byte budget".into()); }
    let mut next_item = 0usize;
    let mut current_item = None;
    let mut owners = Vec::new();
    let selection = conditional_format_xml::extract(BufReader::new(entry.take(MAX_PART_BYTES + 1)),
        XmlSelectionLimits::default(), |path, _element| {
            if path.len() == 2 && path[0].is_main("sst") && path[1].is_main("si") {
                current_item = Some(next_item); next_item += 1;
            }
            if path.len() == 3 && path[0].is_main("sst") && path[1].is_main("si") && path[2].is_main("r") {
                owners.push(current_item.ok_or("Native shared run has no string owner")?);
                return Ok(true);
            }
            Ok(false)
        })?;
    if !selection.root.is_main("sst") { return Err("Invalid native shared string root".into()); }
    let mut result: BTreeMap<usize, Vec<NativeRun>> = BTreeMap::new();
    for (owner, run) in owners.into_iter().zip(selection.fragments) {
        if let Some(run) = native_run(&run)? { result.entry(owner).or_default().push(run); }
    }
    result.retain(|_, runs| runs.iter().any(|run| run.marks.has_false()));
    Ok(result)
}

pub(super) fn restore(bytes: &[u8], sheets: &mut [SheetPayload]) -> Result<(), String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let parts = xlsx_parts::workbook_parts(&mut archive)?;
    let shared = shared_runs(&mut archive, &parts.workbook_path)?;
    let mut patches = Vec::new();
    for part in parts.sheets {
        let Some(sheet_index) = sheets.iter().position(|sheet| sheet.name == part.name) else { continue; };
        let sheet = &sheets[sheet_index];
        let owners: BTreeMap<_, _> = sheet.cells.iter().enumerate().filter(|(_, cell)| !cell.rich_text.is_empty())
            .map(|(index, cell)| ((cell.row, cell.col), index)).collect();
        if owners.is_empty() { continue; }
        let entry = archive.by_name(&part.path).map_err(|error| error.to_string())?;
        if entry.size() > MAX_PART_BYTES { return Err("Native rich font worksheet exceeds its byte budget".into()); }
        let selection = conditional_format_xml::extract(BufReader::new(entry.take(MAX_PART_BYTES + 1)),
            XmlSelectionLimits::default(), |path, element| {
                Ok(path.len() == 4 && path[0].is_main("worksheet") && path[1].is_main("sheetData")
                    && path[2].is_main("row") && path[3].is_main("c")
                    && matches!(element.attribute_ns("", "t"), Some("inlineStr" | "s"))
                    && element.attribute_ns("", "r").and_then(crate::parser::parse_cell_address)
                        .is_some_and(|address| owners.contains_key(&address)))
            })?;
        for cell_source in selection.fragments {
            let address = cell_source.attribute_ns("", "r").and_then(crate::parser::parse_cell_address)
                .ok_or("Invalid native rich font cell address")?;
            let cell_index = *owners.get(&address).ok_or("Native rich font cell has no payload owner")?;
            let inline;
            let runs = if cell_source.attribute_ns("", "t") == Some("s") {
                let shared_index = cell_source.child("v").ok_or("Native rich font cell has no shared string")?
                    .text.trim().parse::<usize>().map_err(|error| error.to_string())?;
                let Some(runs) = shared.get(&shared_index) else { continue; }; runs
            } else {
                let source = cell_source.child("is").ok_or("Native inline rich font cell has no string")?;
                inline = source.children.iter().filter(|node| node.is_main("r")).map(native_run)
                    .collect::<Result<Vec<_>, _>>()?.into_iter().flatten().collect::<Vec<_>>();
                if !inline.iter().any(|run| run.marks.has_false()) { continue; }
                &inline
            };
            let target = &sheet.cells[cell_index].rich_text;
            if runs.len() != target.len() || runs.iter().zip(target).any(|(source, target)| source.text != target.text) {
                return Err("Native rich font runs do not match their current payload owner".into());
            }
            for (run_index, run) in runs.iter().enumerate().filter(|(_, run)| run.marks.has_false()) {
                if patches.len() >= MAX_PATCHES { return Err("Native rich font corrections exceed their patch budget".into()); }
                patches.push((sheet_index, cell_index, run_index, run.marks));
            }
        }
    }
    // No partial font projection if a later source fails validation.
    for (sheet, cell, run, marks) in patches { marks.apply(&mut sheets[sheet].cells[cell].rich_text[run].font); }
    Ok(())
}
