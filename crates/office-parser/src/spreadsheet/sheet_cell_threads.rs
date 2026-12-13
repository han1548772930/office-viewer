//! XLSX person relationships, thread/reply parsing and legacy placeholder reconciliation.
//! Ported from ONLYOFFICE ThreadedComments.cpp and CWorksheet::PrepareComments, 17bd0351.

use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write as _;
use std::io::{Read, Seek};

use office_io_common::conditional_format_xml::{self as xml, Element};
use office_io_common::sheet_cell_notes::{self as notes, CellNote};
use office_io_common::sheet_cell_threads::{self as threads, CellThread, Mention, Message, Person};
use sha2::{Digest, Sha256};
use zip::ZipArchive;

use crate::sheet_cell_notes::address;
use crate::xlsx_parts::{self as parts, Relationship};

type Position = (u32, u16);
type People = BTreeMap<String, Person>;
const ZERO_GUID: &str = "{00000000-0000-0000-0000-000000000000}";

#[derive(Default)]
pub(crate) struct ThreadBudget {
    xml_bytes: usize,
    projection_bytes: usize,
    messages: usize,
    ids: BTreeSet<String>,
}

impl ThreadBudget {
    fn read<R: Read + Seek>(
        &mut self,
        archive: &mut ZipArchive<R>,
        path: &str,
    ) -> Result<Element, String> {
        let limit = threads::MAX_BYTES
            .saturating_sub(self.xml_bytes)
            .min(threads::MAX_PART_BYTES);
        let text = parts::required_xml_part_bounded(archive, path, limit as u64)?;
        self.xml_bytes += text.len();
        xml::parse(&text).map_err(|error| format!("Invalid XLSX discussion part {path}: {error}"))
    }

    fn add_bytes(&mut self, bytes: usize) -> Result<(), String> {
        self.projection_bytes = self.projection_bytes.saturating_add(bytes);
        if self.projection_bytes > threads::MAX_BYTES {
            return Err("XLSX discussion model exceeds its byte budget".into());
        }
        Ok(())
    }

    fn add_message(&mut self) -> Result<(), String> {
        self.messages += 1;
        if self.messages > threads::MAX_MESSAGES {
            return Err("XLSX discussion message count exceeds its budget".into());
        }
        Ok(())
    }
}

fn attrs<'a>(node: &'a Element, name: &str) -> Option<&'a str> {
    node.attribute_ns("", name)
}

fn relationship(owner: &str, rels: &[Relationship], kind: &str) -> Result<Option<String>, String> {
    let mut matches = rels.iter().filter(|rel| rel.type_uri == kind);
    let Some(rel) = matches.next() else {
        return Ok(None);
    };
    if rel.external || matches.next().is_some() {
        return Err("Invalid XLSX discussion relationship".into());
    }
    parts::resolve_target(owner, &rel.target)
        .map(Some)
        .ok_or_else(|| "Invalid XLSX discussion part path".into())
}

fn children<'a>(node: &'a Element, name: &'a str) -> impl Iterator<Item = &'a Element> {
    node.children
        .iter()
        .filter(move |child| child.is(threads::NAMESPACE, name))
}

pub(crate) fn read_people<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    workbook_path: &str,
    budget: &mut ThreadBudget,
) -> Result<People, String> {
    let rels = parts::relationships(&parts::required_xml_part(
        archive,
        &parts::relationship_part_path(workbook_path),
    )?)?;
    let mut people = People::new();
    let Some(path) = relationship(workbook_path, &rels, threads::PERSON_REL)? else {
        return Ok(people);
    };
    let root = budget.read(archive, &path)?;
    if !root.is(threads::NAMESPACE, "personList") {
        return Err("Invalid XLSX person list root".into());
    }
    for node in children(&root, "person") {
        let id = attrs(node, "id")
            .and_then(threads::normalize_id)
            .ok_or("Invalid XLSX discussion person ID")?;
        let person = Person::new(
            id.clone(),
            attrs(node, "displayName")
                .map(notes::decode_text)
                .unwrap_or_default(),
            attrs(node, "userId").map(notes::decode_text),
            attrs(node, "providerId").map(notes::decode_text),
        );
        person.validate()?;
        budget.add_bytes(person.projected_bytes())?;
        if people.len() >= threads::MAX_MESSAGES || people.insert(id, person).is_some() {
            return Err("Duplicate person or XLSX discussion person limit exceeded".into());
        }
    }
    Ok(people)
}

pub(crate) fn unreferenced_people<'a>(
    mut people: People,
    records: impl Iterator<Item = &'a CellThread>,
) -> Vec<Person> {
    for thread in records {
        for message in thread.messages() {
            people.remove(&message.author.id);
            for mention in &message.mentions {
                people.remove(&mention.person.id);
            }
        }
        if people.is_empty() { break; }
    }
    people.into_values().collect()
}

fn person(
    people: &People,
    raw_id: Option<&str>,
    budget: &mut ThreadBudget,
) -> Result<Person, String> {
    let id = raw_id
        .and_then(threads::normalize_id)
        .ok_or("Invalid XLSX discussion person reference")?;
    let author = people
        .get(&id)
        .ok_or("XLSX discussion references a missing person")?;
    budget.add_bytes(author.projected_bytes())?;
    Ok(author.clone())
}

fn derived_id(owner: &str, cell: Position, purpose: &str, source: &str, ordinal: usize) -> String {
    let digest = Sha256::digest(format!(
        "office-viewer/thread/{owner}/{}/{}/{purpose}/{source}/{ordinal}",
        cell.0, cell.1
    ));
    let mut result = String::with_capacity(38);
    result.push('{');
    for (index, mut byte) in digest.iter().copied().take(16).enumerate() {
        if matches!(index, 4 | 6 | 8 | 10) {
            result.push('-');
        }
        if index == 6 {
            byte = (byte & 0x0f) | 0x80;
        }
        if index == 8 {
            byte = (byte & 0x3f) | 0x80;
        }
        let _ = write!(result, "{byte:02X}");
    }
    result.push('}');
    result
}

fn message(
    node: &Element,
    id: String,
    people: &People,
    budget: &mut ThreadBudget,
) -> Result<Message, String> {
    budget.add_message()?;
    let author = person(people, attrs(node, "personId"), budget)?;
    let mut texts = children(node, "text");
    let mut lists = children(node, "mentions");
    let text_node = texts.next();
    let list = lists.next();
    if texts.next().is_some() || lists.next().is_some() {
        return Err("Duplicate XLSX discussion body or mention list".into());
    }
    let text = text_node
        .map(|node| {
            // Excel/ONLYOFFICE append a single sentinel newline, outside the user's text.
            notes::decode_text(node.text.strip_suffix('\n').unwrap_or(&node.text))
        })
        .unwrap_or_default();
    budget.add_bytes(threads::MESSAGE_BYTES + text.len())?;
    let mut mentions = Vec::new();
    if let Some(list) = list {
        for mention in children(list, "mention") {
            if mentions.len() >= threads::MAX_TEXT_UNITS {
                return Err("Too many XLSX discussion mentions".into());
            }
            let id = attrs(mention, "mentionId")
                .and_then(threads::normalize_id)
                .ok_or("Invalid XLSX discussion mention ID")?;
            let native = attrs(mention, "mentionpersonId");
            let alias = attrs(mention, "mentionPersonId");
            let target = person(people, native.or(alias), budget)?;
            if native.is_some() && alias.is_some_and(|value| {
                threads::normalize_id(value).as_deref() != Some(target.id.as_str())
            }) {
                return Err("Conflicting XLSX discussion mention identities".into());
            }
            let numeric = |name| {
                attrs(mention, name)
                    .and_then(|value| value.parse::<u32>().ok())
                    .ok_or("Invalid XLSX discussion mention position")
            };
            budget.add_bytes(threads::MENTION_BYTES)?;
            mentions.push(Mention::new(
                id,
                target,
                numeric("startIndex")?,
                numeric("length")?,
            ));
        }
    }
    let record = Message::new(
        id,
        author,
        text,
        attrs(node, "dT").map(str::to_owned),
        mentions,
    );
    record.validate()?;
    Ok(record)
}

fn read_threads(
    root: &Element,
    owner: &str,
    people: &People,
    budget: &mut ThreadBudget,
) -> Result<BTreeMap<Position, CellThread>, String> {
    if !root.is(threads::NAMESPACE, "ThreadedComments")
        && !root.is(threads::NAMESPACE, "threadedComments")
    {
        return Err("Invalid XLSX threaded comments root".into());
    }
    let mut by_cell = BTreeMap::new();
    let mut by_id = BTreeMap::new();
    let mut replies = Vec::new();
    // Keep the original parent key until every reply has been resolved. Never
    // pick the first or last of multiple zero roots for an unlocated reply.
    let mut zero_root = None;
    let mut ambiguous_zero_root = false;
    for (index, node) in children(root, "threadedComment").enumerate() {
        let position = attrs(node, "ref")
            .map(|value| address(value).ok_or("Invalid XLSX discussion cell reference"))
            .transpose()?;
        let valid_id = |value| threads::normalize_id(value).ok_or("Invalid XLSX discussion GUID");
        let id = valid_id(attrs(node, "id").ok_or("Missing XLSX discussion ID")?)?;
        let zero = id == ZERO_GUID;
        let id = if zero {
            derived_id(owner, position.unwrap_or_default(), "zero-id", &id, index)
        } else {
            id
        };
        if !budget.ids.insert(id.clone()) {
            return Err("Duplicate XLSX discussion message ID".into());
        }
        let record = message(node, id, people, budget)?;
        if let Some(parent) = attrs(node, "parentId").map(valid_id).transpose()? {
            replies.push((parent, position, record));
            continue;
        }
        let cell = position.ok_or("Missing XLSX discussion root cell")?;
        let done = match attrs(node, "done") {
            Some("1" | "true" | "on") => true,
            None | Some("0" | "false" | "off") => false,
            _ => return Err("Invalid XLSX discussion resolved flag".into()),
        };
        if zero && zero_root.replace(cell).is_some() {
            ambiguous_zero_root = true;
        }
        by_id.insert(record.id.clone(), cell);
        if by_cell
            .insert(cell, CellThread::new(cell.0, cell.1, done, record))
            .is_some()
        {
            return Err("Duplicate XLSX discussion roots in a cell".into());
        }
    }
    for (parent, position, reply) in replies {
        let cell = if parent == ZERO_GUID {
            // Older producers use the reply's explicit cell in preference to
            // the zero parent key. Without a cell only the raw key can bind.
            position.or(if ambiguous_zero_root { None } else { zero_root })
        } else {
            by_id.get(&parent).copied()
        };
        let thread = cell
            .and_then(|cell| by_cell.get_mut(&cell))
            .ok_or("XLSX discussion reply has no root")?;
        if position.is_some_and(|cell| cell != (thread.row, thread.col)) {
            return Err("XLSX discussion reply belongs to another cell".into());
        }
        thread.replies.push(reply);
    }
    // Native part order is stable for timestamps that tie or are missing.
    // Excel's root/reply model is flat; replies are never rooted at another reply.
    Ok(by_cell)
}

fn copy_thread(
    original: &CellThread,
    owner: &str,
    cell: Position,
    budget: &mut ThreadBudget,
) -> Result<CellThread, String> {
    for message in original.messages() {
        budget.add_message()?;
        budget.add_bytes(message.projected_bytes())?;
    }
    let mut result = original.clone();
    for (index, message) in std::iter::once(&mut result.root)
        .chain(&mut result.replies)
        .enumerate()
    {
        message.id = derived_id(owner, cell, "legacy-copy", &message.id, index);
        if !budget.ids.insert(message.id.clone()) {
            return Err("Duplicate reconciled XLSX discussion ID".into());
        }
        for (slot, mention) in message.mentions.iter_mut().enumerate() {
            mention.id = derived_id(owner, cell, &message.id, &mention.id, slot);
        }
    }
    Ok(result)
}

#[cfg(test)]
mod tests {
    use std::io::{Cursor, Read};

    use serde_json::{Value, json};
    use zip::ZipArchive;

    use crate::parse_office_bytes;

    #[test]
    fn unlocated_zero_parent_requires_one_original_zero_root() {
        use super::{People, Person, ThreadBudget, ZERO_GUID, read_threads, threads, xml};
        let person = "{ABCDEFAB-1234-4000-8000-000000000001}";
        let other = "{ABCDEFAB-1234-4000-8000-000000000002}";
        let people = People::from([(person.into(), Person::new(person.into(), "Li".into(), None, None))]);
        let parse = |location: &str, roots: &str| {
            let raw = format!(r#"<ThreadedComments xmlns="{}">
                <threadedComment personId="{person}" id="{ZERO_GUID}" parentId="{ZERO_GUID}" {location}><text>early</text></threadedComment>
                <threadedComment personId="{person}" id="{other}" ref="C3"><text>other</text></threadedComment>
                {roots}</ThreadedComments>"#, threads::NAMESPACE);
            read_threads(&xml::parse(&raw).unwrap(), "sheet1", &people, &mut ThreadBudget::default())
        };
        let first = format!(r#"<threadedComment personId="{person}" id="{ZERO_GUID}" ref="B2"/>"#);
        let both = format!(r#"{first}<threadedComment personId="{person}" id="{ZERO_GUID}" ref="A1"/>"#);
        let threads = parse("", &first).unwrap();
        let thread = &threads[&(1, 1)];
        assert_eq!(thread.replies[0].text, "early");
        assert_ne!(thread.root.id, ZERO_GUID);
        assert_ne!(thread.root.id, thread.replies[0].id);
        assert!(threads[&(2, 2)].replies.is_empty());
        assert_eq!(parse("", &first).unwrap()[&(1, 1)].root.id, thread.root.id);
        assert!(parse("", "").is_err());
        assert!(parse("", &both).is_err());
        assert!(parse(r#"ref="D4""#, &both).is_err());
        assert_eq!(parse(r#"ref="A1""#, &both).unwrap()[&(0, 0)].replies.len(), 1);
    }

    #[test]
    fn mention_aliases_must_name_the_same_person_and_bodies_are_singletons() {
        use super::{People, Person, ThreadBudget, message, threads, xml};
        let id = "{ABCDEFAB-1234-4000-8000-000000000001}";
        let other = "{ABCDEFAB-1234-4000-8000-000000000002}";
        let people = People::from([(id.into(), Person::new(id.into(), "Li".into(), None, None)),
            (other.into(), Person::new(other.into(), "Li".into(), None, None))]);
        let parse = |alias: &str, extra: &str| {
            let raw = format!(r#"<threadedComment xmlns="{}" personId="{id}"><text>@Li</text>
                <mentions><mention mentionId="{other}" mentionpersonId="{id}" mentionPersonId="{alias}" startIndex="0" length="3"/></mentions>
                {extra}</threadedComment>"#, threads::NAMESPACE);
            message(&xml::parse(&raw).unwrap(), id.into(), &people, &mut ThreadBudget::default())
        };
        let record = parse("abcdefab-1234-4000-8000-000000000001", "").unwrap();
        assert_eq!(record.mentions[0].person.id, id);
        assert!(parse(other, "").is_err());
        assert!(parse("", "").is_err());
        assert!(parse(id, "<mentions/>").is_err());
        assert!(parse(id, "<text>unrelated</text>").is_err());
    }

    #[test]
    fn projected_budget_counts_directory_once_and_every_author_and_mention() {
        use super::{People, Person, ThreadBudget, message, threads, xml};
        let id = "{ABCDEFAA-1234-4000-8000-000000000001}";
        let person = Person::new(id.into(), "李".into(), None, None);
        let directory = person.projected_bytes();
        let people = People::from([(id.to_string(), person)]);
        let raw = format!(r#"<threadedComment xmlns="{}" personId="{id}"><text>@李</text>
            <mentions><mention mentionId="abcdefab-1234-4000-8000-000000000003" mentionPersonId="{id}" startIndex="0" length="2"/></mentions></threadedComment>"#, threads::NAMESPACE);
        let node = xml::parse(&raw).unwrap();
        let mut budget = ThreadBudget::default();
        budget.add_bytes(directory).unwrap();
        let record = message(&node, id.into(), &people, &mut budget).unwrap();
        assert_eq!(budget.projection_bytes, directory + record.projected_bytes());
        budget.projection_bytes = threads::MAX_BYTES - record.projected_bytes();
        message(&node, id.into(), &people, &mut budget).unwrap();
        assert_eq!(budget.projection_bytes, threads::MAX_BYTES);
        budget.projection_bytes -= record.projected_bytes() - 1;
        assert!(message(&node, id.into(), &people, &mut budget).is_err());
    }

    #[test]
    fn unbraced_discussion_ids_share_one_canonical_directory_and_carrier() {
        let author = json!({"id":"abcdefab-1234-4000-8000-000000000001","displayName":"Li"});
        let root = "abcdefab-1234-4000-8000-000000000002";
        let record = json!({"row":0,"col":0,"root":{"id":root,"author":author,"text":"@Li",
            "mentions":[{"id":"abcdefab-1234-4000-8000-000000000003","person":author,"start":0,"length":3}]},
            "replies":[{"id":"abcdefab-1234-4000-8000-000000000004","text":"ok","author":author}]});
        let book = json!({"kind":"workbook","sheets":[{"id":"data","name":"Data","cells":{},"cellThreads":[record]}]});
        let (bytes, _) = office_writer::export_xlsx_bytes(&book.to_string()).unwrap();
        let mut zip = ZipArchive::new(Cursor::new(&bytes)).unwrap();
        for name in ["xl/persons/person.xml", "xl/threadedComments/threadedComment1.xml", "xl/comments1.xml"] {
            let mut xml = String::new();
            zip.by_name(name).unwrap().read_to_string(&mut xml).unwrap();
            assert!(!xml.contains("abcdefab-"));
            assert!(xml.contains("{ABCDEFAB-1234-4000-8000-"));
            if name.contains("threadedComment") {
                assert!(xml.contains(r#"parentId="{ABCDEFAB-1234-4000-8000-000000000002}""#));
                assert!(xml.contains(r#"mentionId="{ABCDEFAB-1234-4000-8000-000000000003}""#));
            }
        }
        let opened = serde_json::to_value(parse_office_bytes(&bytes, "ids.xlsx").unwrap()).unwrap();
        let thread = &opened["payload"]["data"]["sheets"][0]["cellThreads"][0];
        assert_eq!(thread["root"]["id"], "{ABCDEFAB-1234-4000-8000-000000000002}");
        assert_eq!(thread["replies"][0]["author"], thread["root"]["mentions"][0]["person"]);
    }

    #[test]
    fn reply_mentions_reopen_with_one_directory_and_distinct_namesakes() {
        let first = json!({"id":"{10000000-0000-4000-8000-000000000001}","displayName":"Li🧮","providerId":"OfficeViewer","userId":"first"});
        let second = json!({"id":"{10000000-0000-4000-8000-000000000002}","displayName":"Li🧮","providerId":"OfficeViewer","userId":"second"});
        let root = "{10000000-0000-4000-8000-000000000003}";
        let thread = json!({"row":0,"col":0,"resolved":true,"root":{"id":root,"author":first,"text":"Question"},
            "replies":[{"id":"{10000000-0000-4000-8000-000000000004}","author":second,"text":"🧮\n@Li🧮 answer\n",
            "mentions":[{"id":"{10000000-0000-4000-8000-000000000005}","person":first,"start":3,"length":5}]}]});
        let other = json!({"row":1,"col":1,"resolved":false,"root":{"id":"{10000000-0000-4000-8000-000000000006}","author":second,"text":"Another"}});
        let book = json!({"kind":"workbook","sheets":[
            {"id":"a","name":"A","cells":{},"cellThreads":[thread]},
            {"id":"b","name":"B","cells":{},"cellThreads":[other]}
        ]});
        let (bytes, _) = office_writer::export_xlsx_bytes(&book.to_string()).unwrap();
        let mut zip = ZipArchive::new(Cursor::new(&bytes)).unwrap();
        let mut xml = String::new();
        zip.by_name("xl/persons/person.xml").unwrap().read_to_string(&mut xml).unwrap();
        assert_eq!(xml.matches("<person ").count(), 2);
        xml.clear();
        zip.by_name("xl/threadedComments/threadedComment1.xml").unwrap().read_to_string(&mut xml).unwrap();
        assert!(xml.contains(&format!("parentId=\"{root}\"")));
        let opened = serde_json::to_value(parse_office_bytes(&bytes, "reply.xlsx").unwrap()).unwrap();
        let sheets = &opened["payload"]["data"]["sheets"];
        assert_eq!(sheets[0]["cellThreads"][0], thread);
        assert_eq!(sheets[1]["cellThreads"][0]["root"]["author"], second);
    }

    #[test]
    fn native_revision_uid_can_follow_a_renamed_carrier_but_cannot_override_another_root() {
        use super::{CellNote, CellThread, ThreadBudget, reconcile_legacy};
        use std::collections::BTreeMap;
        let id = "{10000000-0000-4000-8000-000000000002}";
        let other = "{10000000-0000-4000-8000-000000000003}";
        let thread = |row, id: &str| serde_json::from_value::<CellThread>(json!({"row":row,"col":1,"root":{
            "id":id,"text":"original","author":{"id":"{10000000-0000-4000-8000-000000000001}","displayName":"Li"}
        },"replies":[],"resolved":false})).unwrap();
        let mut notes = BTreeMap::from([((5, 2), CellNote { row: 5, col: 2, author: "Edited".into(), ..Default::default() })]);
        let ids = BTreeMap::from([((5, 2), id.to_owned())]);
        let mut budget = ThreadBudget::default();
        let roots = || BTreeMap::from([((1, 1), thread(1, id)), ((2, 1), thread(2, other))]);
        let mut collision = BTreeMap::from([((2, 1), CellNote { row: 2, col: 1, author: "Edited".into(), ..Default::default() })]);
        let conflicting = BTreeMap::from([((2, 1), id.to_owned())]);
        assert!(reconcile_legacy(roots(), &mut collision, &conflicting, "s", &mut budget).is_err());
        assert!(collision.contains_key(&(2, 1)));
        let moved = reconcile_legacy(roots(), &mut notes, &ids, "s", &mut budget).unwrap();
        assert!(notes.is_empty());
        assert_eq!(moved.len(), 2);
        assert_eq!(moved[0].root.id, other);
        assert_eq!((moved[1].row, moved[1].col), (5, 2));
        assert_eq!(moved[1].root.text, "original");
        notes.insert((5, 2), CellNote { row: 5, col: 2, author: format!("tc={id}"), ..Default::default() });
        let legacy = reconcile_legacy(roots(), &mut notes, &ids, "s", &mut budget).unwrap();
        assert_eq!(legacy.len(), 1);
        assert_eq!(legacy[0].root.id, id);
        notes.insert((5, 2), CellNote { row: 5, col: 2, author: format!("tc={other}"), ..Default::default() });
        let roots = BTreeMap::from([((1, 1), thread(1, id)), ((2, 1), thread(2, other))]);
        assert!(reconcile_legacy(roots, &mut notes, &ids, "s", &mut budget).is_err());
        assert!(notes.contains_key(&(5, 2)));
    }

    #[test]
    fn exact_relocation_precedes_same_cell_fallback_regardless_of_scan_order() {
        use super::{CellNote, CellThread, ThreadBudget, reconcile_legacy};
        use std::collections::BTreeMap;
        let root = "{10000000-0000-4000-8000-000000000002}";
        let thread: CellThread = serde_json::from_value(json!({"row":3,"col":1,"root":{
            "id":root,"text":"discussion","author":{"id":"{10000000-0000-4000-8000-000000000001}","displayName":"Li"}
        },"replies":[],"resolved":true})).unwrap();
        let old = CellNote { row: 3, col: 1, author: "tc={20000000-0000-4000-8000-000000000009}".into(),
            text: "private note".into(), visible: true, ..Default::default() };
        for (row, renamed) in [(0, false), (7, false), (0, true), (7, true)] {
            let mut ids = BTreeMap::new();
            let author = if renamed {
                ids.insert((row, 1), root.to_owned());
                "Changed".to_owned()
            } else { format!("tc={root}") };
            let carrier = CellNote { row, col: 1, author, ..Default::default() };
            let mut notes = BTreeMap::from([((3, 1), old.clone()), ((row, 1), carrier)]);
            let result = reconcile_legacy(BTreeMap::from([((3, 1), thread.clone())]),
                &mut notes, &ids, "sheet1", &mut ThreadBudget::default()).unwrap();
            assert_eq!(result.len(), 1);
            assert_eq!((result[0].row, result[0].col), (row, 1));
            assert_eq!(result[0].root.id, root);
            assert!(result[0].resolved);
            assert_eq!(notes, BTreeMap::from([((3, 1), old.clone())]));
        }
        // Without the competing relocation retain the original compatibility path.
        let mut notes = BTreeMap::from([((3, 1), old)]);
        let result = reconcile_legacy(BTreeMap::from([((3, 1), thread)]), &mut notes,
            &BTreeMap::new(), "sheet1", &mut ThreadBudget::default()).unwrap();
        assert_eq!(result[0].root.id, root);
        assert!(notes.is_empty());
    }

    #[test]
    fn unbound_tc_authors_do_not_consume_notes_or_suppress_unrelated_threads() {
        use super::{CellNote, CellThread, ThreadBudget, reconcile_legacy};
        use std::collections::BTreeMap;
        let root = "{10000000-0000-4000-8000-000000000002}";
        let thread: CellThread = serde_json::from_value(json!({"row":1,"col":1,"root":{
            "id":root,"text":"discussion","author":{"id":"{10000000-0000-4000-8000-000000000001}","displayName":"Li"}
        },"replies":[],"resolved":false})).unwrap();
        let orphan = CellNote { row: 2, col: 3, author: "tc={20000000-0000-4000-8000-000000000009}".into(),
            text: "preserved".into(), visible: true, ..Default::default() };
        let mut notes = BTreeMap::from([((2, 3), orphan.clone())]);
        let mut budget = ThreadBudget::default();
        let discussions = reconcile_legacy(BTreeMap::from([((1, 1), thread.clone())]), &mut notes, &BTreeMap::new(), "sheet1", &mut budget).unwrap();
        assert_eq!(discussions.len(), 1);
        assert_eq!(discussions[0].root.id, root);
        assert_eq!(notes[&(2, 3)], orphan);
        for row in [4, 5] {
            notes.insert((row, 0), CellNote { row, col: 0, author: format!("tc={root}"), ..Default::default() });
        }
        let moved = reconcile_legacy(BTreeMap::from([((1, 1), thread)]), &mut notes, &BTreeMap::new(), "sheet1", &mut budget).unwrap();
        assert_eq!(moved.len(), 2);
        assert_eq!((moved[0].row, moved[1].row), (4, 5));
        assert_eq!(moved[0].root.id, root);
        assert_ne!(moved[1].root.id, root);
        assert_eq!(notes, BTreeMap::from([((2, 3), orphan)]));
    }

    #[test]
    fn retained_people_reopen_without_threads_and_exclude_later_sheet_mentions() {
        let retained = json!({"id":"{ABCDEFAB-1234-4000-8000-000000000001}",
            "displayName":"甲 & 乙", "providerId":"native", "userId":"id1"});
        let mut model = json!({"kind":"workbook","name":"People",
            "metadata":{"nativeThreadPeople":[retained]},
            "sheets":[{"id":"a","name":"A","cells":{}},{"id":"b","name":"B","cells":{}}]});
        let reopen = |book: &Value| {
            let (bytes, _) = office_writer::export_xlsx_bytes(&book.to_string()).unwrap();
            let mut package = ZipArchive::new(Cursor::new(&bytes)).unwrap();
            assert!(package.by_name("xl/persons/person.xml").is_ok());
            let result = serde_json::to_value(parse_office_bytes(&bytes, "people.xlsx").unwrap()).unwrap();
            result["payload"]["data"].clone()
        };
        let first = reopen(&model);
        assert_eq!(first["nativeThreadPeople"], json!([retained]));
        let mentioned = json!({"id":"{ABCDEFAB-1234-4000-8000-000000000002}","displayName":"Li"});
        let author = json!({"id":"{ABCDEFAB-1234-4000-8000-000000000003}","displayName":"Zhou"});
        model["metadata"]["nativeThreadPeople"] = json!([retained, mentioned, author]);
        model["sheets"][1]["cellThreads"] = json!([{"row":0,"col":0,"resolved":false,"root":{
            "id":"{ABCDEFAB-1234-4000-8000-000000000004}","author":author,"text":"@Li",
            "mentions":[{"id":"{ABCDEFAB-1234-4000-8000-000000000005}","person":mentioned,"start":0,"length":3}]}}]);
        let second = reopen(&model);
        assert_eq!(second["nativeThreadPeople"], first["nativeThreadPeople"]);
        assert_eq!(second["sheets"][1]["cellThreads"], model["sheets"][1]["cellThreads"]);
        model["metadata"]["nativeThreadPeople"] = json!([]);
        assert!(reopen(&model).get("nativeThreadPeople").is_none());
    }

    #[test]
    fn spreadsheetml_note_and_modern_thread_reopen_together_through_xlsx() {
        let source = r#"<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Worksheet ss:Name="Data"><Table><Row><Cell><Data ss:Type="String">unchanged</Data><Comment ss:Author="Legacy"><Data>Legacy text</Data></Comment></Cell></Row></Table></Worksheet></Workbook>"#;
        let old = serde_json::to_value(
            parse_office_bytes(source.as_bytes(), "legacy.xml").expect("Excel 2003 XML workbook"),
        )
        .expect("serializable XML projection");
        let notes = &old["payload"]["data"]["sheets"][0]["cellNotes"];
        assert_eq!(notes[0]["text"], "Legacy text");
        let person = json!({"id":"{10000000-0000-4000-8000-000000000001}","displayName":"Li"});
        let thread = json!({"row":1,"col":1,"resolved":true,"root":{
            "id":"{10000000-0000-4000-8000-000000000002}","author":person,"text":"🧮 @Li\r\nkept\n",
            "mentions":[{"id":"{10000000-0000-4000-8000-000000000003}","person":person,"start":3,"length":3}]
        },"replies":[{"id":"{10000000-0000-4000-8000-000000000004}","author":person,"text":"First reply","date":"2026-12-04T12:00:00Z"},
        {"id":"{10000000-0000-4000-8000-000000000005}","author":person,"text":"Second reply","date":"2026-12-04T12:00:00Z"}]});
        let workbook = json!({"kind":"workbook","name":"Comments","sheets":[{"id":"data","name":"Data","cells":{},"cellNotes":notes,"cellThreads":[thread]}]});
        let (bytes, warnings) =
            office_writer::export_xlsx_bytes(&workbook.to_string()).expect("native XLSX writer");
        assert!(
            warnings.is_empty(),
            "modeled threads and Notes are not dropped: {warnings:?}"
        );
        let mut zip = ZipArchive::new(Cursor::new(&bytes)).expect("valid XLSX package");
        let mut xml = String::new();
        zip.by_name("xl/comments1.xml")
            .expect("legacy carriers")
            .read_to_string(&mut xml)
            .expect("legacy XML");
        assert!(
            xml.contains("xr:uid=\"{10000000-0000-4000-8000-000000000002}\""),
            "compatible legacy carrier has root identity"
        );
        assert!(
            xml.contains("Legacy text"),
            "legacy author text is emitted separately"
        );
        assert!(
            zip.by_name("xl/persons/person.xml").is_ok(),
            "the workbook owns a native person part"
        );
        let reopened: Value = serde_json::to_value(
            parse_office_bytes(&bytes, "threads.xlsx")
                .expect("reopen independent native file parts"),
        )
        .expect("serializable XLSX projection");
        let sheet = &reopened["payload"]["data"]["sheets"][0];
        assert_eq!(
            sheet["cellNotes"].as_array().expect("legacy notes").len(),
            1
        );
        assert_eq!(sheet["cellNotes"][0]["text"], notes[0]["text"]);
        assert_eq!(sheet["cellThreads"], json!([thread]));
    }
}

/// A legacy client can move, duplicate or remove a placeholder. Preserve the
/// modern payload for an actual move; copied threads receive distinct GUIDs.
pub(crate) fn restore<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    owner: &str,
    rels: &[Relationship],
    people: &People,
    legacy: Option<&mut BTreeMap<Position, CellNote>>,
    identities: &BTreeMap<Position, String>,
    budget: &mut ThreadBudget,
) -> Result<Vec<CellThread>, String> {
    let path = relationship(owner, rels, threads::THREAD_REL)?;
    let threads = if let Some(path) = &path {
        let root = budget.read(archive, path)?;
        read_threads(&root, owner, people, budget)?
    } else {
        BTreeMap::new()
    };
    let Some(legacy) = legacy else {
        return Ok(threads.into_values().collect());
    };
    if path.is_none() {
        return Ok(Vec::new());
    }
    reconcile_legacy(threads, legacy, identities, owner, budget)
}

fn reconcile_legacy(
    threads: BTreeMap<Position, CellThread>,
    legacy: &mut BTreeMap<Position, CellNote>,
    identities: &BTreeMap<Position, String>,
    owner: &str,
    budget: &mut ThreadBudget,
) -> Result<Vec<CellThread>, String> {
    let by_id: BTreeMap<_, _> = threads
        .values()
        .map(|thread| (thread.root.id.as_str(), (thread.row, thread.col)))
        .collect();
    let mut anchors = BTreeMap::<Position, Vec<Position>>::new();
    let mut has_author_directory = false;
    let mut address_only = Vec::new();
    // A legacy client may rename the generated author but preserve xr:uid.
    // Resolve both identities against this worksheet before consuming any Note.
    for (&cell, note) in legacy.iter() {
        let tc = note.author.strip_prefix("tc=").and_then(threads::normalize_id);
        let uid = identities.get(&cell);
        let by_author = tc.as_deref().and_then(|id| by_id.get(id)).copied();
        let by_uid = uid.and_then(|id| by_id.get(id.as_str())).copied();
        if by_author.is_some() && by_uid.is_some() && by_author != by_uid {
            return Err("Conflicting XLSX discussion carrier identities".into());
        }
        let Some(source) = by_author.or(by_uid) else {
            if tc.is_some() && uid.is_none_or(|id| id == ZERO_GUID) && threads.contains_key(&cell) {
                address_only.push(cell);
            }
            continue;
        };
        // A matching revision UID alone identifies this carrier, but says
        // nothing about whether other roots ever had legacy carriers.
        has_author_directory |= by_author.is_some();
        anchors.entry(source).or_default().push(cell);
    }
    // A stale tc= author can still identify an unmoved carrier by address.
    // But a confirmed relocation supersedes that inference. Do not turn an
    // unrelated Note left at the old address into a second discussion.
    for cell in address_only {
        anchors.entry(cell).or_insert_with(|| vec![cell]);
    }
    if !has_author_directory && threads.keys().any(|cell| {
        !anchors.contains_key(cell) && legacy.contains_key(cell)
    }) {
        return Err("Native discussion and legacy Note claim the same cell".into());
    }
    let consumed: Vec<_> = anchors.values().flatten().copied().collect();
    drop(by_id);
    let mut result = Vec::new();
    for (former, mut thread) in threads {
        let Some(cells) = anchors.remove(&former) else {
            // A sheet can have modern records and unrelated, plain Notes but no compatibility markers.
            if !has_author_directory {
                result.push(thread);
            }
            continue;
        };
        let primary = if cells.contains(&former) {
            former
        } else {
            cells[0]
        };
        for cell in cells.into_iter().filter(|&cell| cell != primary) {
            let mut copy = copy_thread(&thread, owner, cell, budget)?;
            (copy.row, copy.col) = cell;
            result.push(copy);
        }
        (thread.row, thread.col) = primary;
        result.push(thread);
    }
    for cell in consumed { legacy.remove(&cell); }
    result.sort_unstable_by_key(|thread| (thread.row, thread.col));
    Ok(result)
}
