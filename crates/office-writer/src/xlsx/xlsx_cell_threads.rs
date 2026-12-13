//! Native XLSX threads, person directory and backward-compatible comment carriers.
//! ONLYOFFICE 17bd0351: ThreadedComments.cpp and BinaryReaderS.cpp/addThreadedComment.

use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write as _;

use office_io_common::sheet_cell_notes::{self as notes, CellNote};
use office_io_common::sheet_cell_threads::{self as threads, CellThread, Message, Person};

use super::{MAIN_NS, WorkbookInput, cell_ref};
use crate::{ExportError, opc::Package};

const PERSON_PATH: &str = "xl/persons/person.xml";
const PERSON_CONTENT: &str = "application/vnd.ms-excel.person+xml";
const THREAD_CONTENT: &str = "application/vnd.ms-excel.threadedcomments+xml";
const XML_LIMIT: usize = threads::MAX_PART_BYTES;

fn add_person<'a>(people: &mut BTreeMap<String, &'a Person>, person: &'a Person, bytes: &mut usize) -> Result<(), ExportError> {
    let id = threads::normalize_id(&person.id).ok_or_else(|| ExportError::invalid("Invalid XLSX discussion person GUID"))?;
    if let Some(existing) = people.get(&id) {
        if existing.display_name != person.display_name || existing.user_id != person.user_id
            || existing.provider_id != person.provider_id {
            return Err(ExportError::invalid("One XLSX discussion person ID has conflicting identities"));
        }
        return Ok(());
    }
    *bytes = bytes.saturating_add(person.projected_bytes());
    if people.len() >= threads::MAX_MESSAGES || *bytes > threads::MAX_BYTES {
        return Err(ExportError::invalid("XLSX discussion person directory exceeds the workbook budget"));
    }
    people.insert(id, person);
    Ok(())
}

pub(super) fn collect_people(workbook: &WorkbookInput) -> Result<BTreeMap<String, Cow<'_, Person>>, ExportError> {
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
                add_person(&mut people, &message.author, &mut bytes)?;
                for mention in &message.mentions { add_person(&mut people, &mention.person, &mut bytes)?; }
            }
        }
    }
    let mut directory = people.into_iter().map(|(id, person)| (id, Cow::Borrowed(person))).collect();
    if let Some(source) = workbook.metadata.as_ref().and_then(|value| value.get("nativeThreadPeople")) {
        merge_retained_people(&mut directory, source, &mut bytes)?;
    }
    Ok(directory)
}

fn merge_retained_people(
    directory: &mut BTreeMap<String, Cow<'_, Person>>,
    source: &serde_json::Value,
    bytes: &mut usize,
) -> Result<(), ExportError> {
    let entries = source.as_array().filter(|items| items.len() <= threads::MAX_MESSAGES)
        .ok_or_else(|| ExportError::invalid("Invalid retained XLSX person directory"))?;
    let mut seen = BTreeSet::new();
    for entry in entries {
        if !entry.as_object().is_some_and(|fields| fields.iter().all(|(key, value)| {
            matches!(key.as_str(), "id" | "displayName" | "userId" | "providerId") && value.is_string()
        })) {
            return Err(ExportError::invalid("Invalid retained XLSX discussion person fields"));
        }
        let person = <Person as serde::Deserialize>::deserialize(entry)
            .map_err(|_| ExportError::invalid("Invalid retained XLSX discussion person"))?;
        person.validate().map_err(ExportError::invalid)?;
        let id = canonical_id(&person.id)?;
        if !seen.insert(id.clone()) {
            return Err(ExportError::invalid("Duplicate retained XLSX discussion person"));
        }
        if let Some(existing) = directory.get(&id) {
            if existing.display_name != person.display_name || existing.user_id != person.user_id
                || existing.provider_id != person.provider_id {
                return Err(ExportError::invalid("Conflicting retained XLSX discussion person"));
            }
            continue;
        }
        *bytes = bytes.saturating_add(person.projected_bytes());
        if directory.len() >= threads::MAX_MESSAGES || *bytes > threads::MAX_BYTES {
            return Err(ExportError::invalid("XLSX discussion person directory exceeds the workbook budget"));
        }
        directory.insert(id, Cow::Owned(person));
    }
    Ok(())
}

fn attr(value: &str) -> String { notes::encode_text(value).replace('\n', "&#10;").replace('\t', "&#9;") }

pub(super) fn write_people(people: BTreeMap<String, Cow<'_, Person>>, package: &mut Package) -> Result<(), ExportError> {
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
    // The workbook directory is emitted after the worksheet parts. Count
    // escaped XML and closing tags as the reader sees them, without a copy.
    let parts = package.proof_parts().filter(|(_, kind, _)| *kind == THREAD_CONTENT)
        .map(|(_, _, data)| data.len());
    check_xml_budget(xml.len(), parts)?;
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
    if xml.len() > XML_LIMIT { return Err(ExportError::invalid("XLSX discussion XML exceeds the part budget")); }
    let filename = format!("threadedComment{}.xml", index + 1);
    package.add_xml(&format!("xl/threadedComments/{filename}"), THREAD_CONTENT, xml)?;
    package.add_relationship(Some(owner), "rIdCellThreads", threads::THREAD_REL, &format!("../threadedComments/{filename}"), false)?;
    Ok(placeholders)
}

fn check_xml_budget(directory: usize, sheets: impl Iterator<Item = usize>) -> Result<(), ExportError> {
    let mut total = 0usize;
    for size in std::iter::once(directory).chain(sheets) {
        total = total.saturating_add(size);
        if size > XML_LIMIT || total > threads::MAX_BYTES {
            return Err(ExportError::invalid("XLSX discussion XML exceeds the part or workbook budget"));
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_directory_survives_without_threads_and_charges_new_references_only_once() {
        let raw = "abcdefab-1234-4000-8000-000000000001";
        let mut directory = BTreeMap::new();
        let mut bytes = 0;
        let value = serde_json::json!([{"id":raw,"displayName":"李","providerId":"native"}]);
        merge_retained_people(&mut directory, &value, &mut bytes).unwrap();
        let first = bytes;
        assert_eq!(directory[&canonical_id(raw).unwrap()].display_name, "李");
        merge_retained_people(&mut directory, &value, &mut bytes).unwrap();
        assert_eq!(bytes, first);
        let conflicting = serde_json::json!([{"id":raw,"displayName":"Other"}]);
        assert!(merge_retained_people(&mut directory, &conflicting, &mut bytes).is_err());
        let duplicate = serde_json::json!([value[0], value[0]]);
        assert!(merge_retained_people(&mut directory, &duplicate, &mut bytes).is_err());
    }

    #[test]
    fn xml_counts_the_closed_directory_and_all_worksheets() {
        assert!(check_xml_budget(XML_LIMIT, [XML_LIMIT; 3].into_iter()).is_ok());
        assert!(check_xml_budget(1, [XML_LIMIT; 4].into_iter()).is_err());
        assert!(check_xml_budget(XML_LIMIT + 1, std::iter::empty()).is_err());
    }

    #[test]
    fn a_reused_person_has_only_one_directory_cost() {
        let raw = "abcdefab-1234-4000-8000-000000000001";
        let person = Person::new(raw.into(), "李".into(), None, None);
        let mut canonical = person.clone();
        canonical.id = canonical_id(raw).unwrap();
        let mut bytes = threads::MAX_BYTES - canonical.projected_bytes();
        let mut people = BTreeMap::new();
        add_person(&mut people, &person, &mut bytes).unwrap();
        add_person(&mut people, &canonical, &mut bytes).unwrap();
        assert_eq!(people.len(), 1);
        assert_eq!(bytes, threads::MAX_BYTES);
        let other = Person::new("abcdefab-1234-4000-8000-000000000002".into(), "李".into(), None, None);
        assert!(add_person(&mut people, &other, &mut bytes).is_err());
    }
}
