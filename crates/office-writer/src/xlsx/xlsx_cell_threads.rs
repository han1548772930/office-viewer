//! Native XLSX threads, person directory and backward-compatible comment carriers.
//! ONLYOFFICE 17bd0351: ThreadedComments.cpp and BinaryReaderS.cpp/addThreadedComment.

use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write as _;

use office_io_common::sheet_cell_notes::{self as notes, CellNote};
use office_io_common::sheet_cell_threads::{self as threads, CellThread, Message, Person};

use super::{MAIN_NS, WorkbookInput, cell_ref};
use crate::{ExportError, opc::Package};

const PERSON_PATH: &str = "xl/persons/person.xml";
const PERSON_CONTENT: &str = "application/vnd.ms-excel.person+xml";
const THREAD_CONTENT: &str = "application/vnd.ms-excel.threadedcomments+xml";
const XML_LIMIT: usize = 16 * 1024 * 1024;

fn add_person<'a>(people: &mut BTreeMap<String, &'a Person>, person: &'a Person) -> Result<(), ExportError> {
    let id = threads::normalize_id(&person.id).ok_or_else(|| ExportError::invalid("Invalid XLSX discussion person GUID"))?;
    if let Some(existing) = people.insert(id, person) && (existing.display_name != person.display_name
        || existing.user_id != person.user_id || existing.provider_id != person.provider_id)
    { return Err(ExportError::invalid("One XLSX discussion person ID has conflicting identities")); }
    Ok(())
}

pub(super) fn collect_people(workbook: &WorkbookInput) -> Result<BTreeMap<String, &Person>, ExportError> {
    let mut people = BTreeMap::new();
    let mut message_ids = BTreeSet::new();
    let mut bytes = 0usize;
    for sheet in &workbook.sheets {
        let mut occupied: BTreeSet<_> = sheet.cell_notes.iter().map(|note| (note.row, note.col)).collect();
        for thread in &sheet.cell_threads {
            if !notes::valid_cell(thread.row, thread.col) || !occupied.insert((thread.row, thread.col)) {
                return Err(ExportError::invalid("Worksheet discussions and Notes may not share a legacy carrier cell"));
            }
            for message in thread.messages() {
                message.validate().map_err(ExportError::invalid)?;
                let id = threads::normalize_id(&message.id).ok_or_else(|| ExportError::invalid("Invalid XLSX discussion message ID"))?;
                bytes = bytes.saturating_add(message.projected_bytes());
                if !message_ids.insert(id) || message_ids.len() > threads::MAX_MESSAGES || bytes > threads::MAX_BYTES {
                    return Err(ExportError::invalid("Duplicate XLSX discussion IDs or the workbook discussion budget was exceeded"));
                }
                add_person(&mut people, &message.author)?;
                for mention in &message.mentions { add_person(&mut people, &mention.person)?; }
            }
        }
    }
    Ok(people)
}

fn attr(value: &str) -> String { notes::encode_text(value).replace('\n', "&#10;").replace('\t', "&#9;") }

pub(super) fn write_people(people: BTreeMap<String, &Person>, package: &mut Package) -> Result<(), ExportError> {
    if people.is_empty() { return Ok(()); }
    let namespace = threads::NAMESPACE;
    let mut xml = format!("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><personList xmlns=\"{namespace}\" xmlns:x=\"{MAIN_NS}\">");
    for (id, person) in people {
        let _ = write!(xml, "<person id=\"{id}\" displayName=\"{}\"", attr(&person.display_name));
        for (name, value) in [("userId", &person.user_id), ("providerId", &person.provider_id)] {
            if let Some(value) = value { let _ = write!(xml, " {name}=\"{}\"", attr(value)); }
        }
        xml.push_str("/>");
        if xml.len() > XML_LIMIT { return Err(ExportError::invalid("XLSX person XML exceeds the part budget")); }
    }
    xml.push_str("</personList>");
    package.add_xml(PERSON_PATH, PERSON_CONTENT, xml)?;
    package.add_relationship(Some("xl/workbook.xml"), "rIdCommentPeople", threads::PERSON_REL, "persons/person.xml", false)
}

fn canonical_id(value: &str) -> Result<String, ExportError> {
    threads::normalize_id(value).ok_or_else(|| ExportError::invalid("Invalid XLSX discussion GUID"))
}

fn write_message(xml: &mut String, message: &Message, cell: &str, parent: Option<&str>, resolved: bool) -> Result<(), ExportError> {
    let _ = write!(xml, "<threadedComment ref=\"{cell}\" personId=\"{}\" id=\"{}\"", canonical_id(&message.author.id)?, canonical_id(&message.id)?);
    if let Some(date) = &message.date { let _ = write!(xml, " dT=\"{}\"", attr(date)); }
    if let Some(parent) = parent { let _ = write!(xml, " parentId=\"{}\"", canonical_id(parent)?); }
    if resolved && parent.is_none() { xml.push_str(" done=\"1\""); }
    // The single trailing newline is a producer compatibility sentinel, not a text edit.
    let _ = writeln!(xml, "><text xml:space=\"preserve\">{}", notes::encode_text(&message.text));
    xml.push_str("</text>");
    if !message.mentions.is_empty() {
        xml.push_str("<mentions>");
        for mention in &message.mentions {
            let _ = write!(xml, "<mention mentionpersonId=\"{}\" mentionId=\"{}\" startIndex=\"{}\" length=\"{}\"/>",
                canonical_id(&mention.person.id)?, canonical_id(&mention.id)?, mention.start, mention.length);
        }
        xml.push_str("</mentions>");
    }
    xml.push_str("</threadedComment>");
    Ok(())
}

fn append_bounded(target: &mut String, input: &str, remaining: &mut usize) {
    for ch in input.chars() {
        let width = ch.len_utf16();
        if *remaining < width { *remaining = 0; break; }
        *remaining -= width;
        target.push(ch);
    }
}

fn compatibility_note(thread: &CellThread, root_id: &str) -> CellNote {
    let mut text = String::new();
    let mut remaining = threads::MAX_TEXT_UNITS;
    for (index, message) in thread.messages().enumerate() {
        let display = if message.author.display_name.is_empty() {
            if index == 0 { "Comment" } else { "Reply" }
        } else { &message.author.display_name };
        for part in [display, ":\n", message.text.as_str(), "\n"] {
            append_bounded(&mut text, part, &mut remaining);
            if remaining == 0 { break; }
        }
        if remaining == 0 { break; }
    }
    CellNote { row: thread.row, col: thread.col, author: format!("tc={root_id}"), text, ..Default::default() }
}

/// Write the modern relationship, then hand the compatibility records to the
/// one worksheet-wide legacy comments part and VML shape writer.
pub(super) fn write_sheet(records: &[CellThread], index: usize, package: &mut Package, owner: &str) -> Result<Vec<CellNote>, ExportError> {
    if records.is_empty() { return Ok(Vec::new()); }
    let namespace = threads::NAMESPACE;
    let mut xml = format!("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><ThreadedComments xmlns=\"{namespace}\" xmlns:x=\"{MAIN_NS}\">");
    let mut sorted: Vec<_> = records.iter().collect();
    sorted.sort_unstable_by_key(|thread| (thread.row, thread.col));
    let mut placeholders = Vec::with_capacity(sorted.len());
    for thread in sorted {
        let cell = cell_ref(thread.row, u32::from(thread.col));
        for (index, message) in thread.messages().enumerate() {
            write_message(&mut xml, message, &cell, (index != 0).then_some(thread.root.id.as_str()), thread.resolved)?;
            if xml.len() > XML_LIMIT { return Err(ExportError::invalid("XLSX discussion XML exceeds the part budget")); }
        }
        placeholders.push(compatibility_note(thread, &canonical_id(&thread.root.id)?));
    }
    xml.push_str("</ThreadedComments>");
    let filename = format!("threadedComment{}.xml", index + 1);
    package.add_xml(&format!("xl/threadedComments/{filename}"), THREAD_CONTENT, xml)?;
    package.add_relationship(Some(owner), "rIdCellThreads", threads::THREAD_REL, &format!("../threadedComments/{filename}"), false)?;
    Ok(placeholders)
}
