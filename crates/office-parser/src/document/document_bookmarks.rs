//! Pair current Word range markers across paragraphs and real stories. Native
//! IDs are local to their story; public identity restoration never supplies a
//! stale range or a stale body.
use std::{collections::{BTreeMap, HashMap, HashSet}, io::Cursor};
use duke_pages::{BlockDetails, DocModel, DocumentBlock, StructuredDocument};
use office_io_common::{chart_xml::{self, Node}, document_bookmarks::{self as contract, BookmarkSourceEntry,
    NativeBookmarkEndpoint, NativeDocumentBookmark}, document_content_controls::{word, word_attribute}};
use serde_json::{Value, json};
use zip::ZipArchive;
use crate::{document_format_sidecar::{Element, parse_xml, read_xml}, document_native_xml::{complete_fragment, scope, standard_word_namespaces},
    document_story_source::{SourceAddress, SourceStory, collect, stories}};

#[derive(Default)]
pub(crate) struct Restoration { pub bookmarks: Vec<NativeDocumentBookmark>, pub unmapped: Vec<Value>, pub warnings: Vec<String> }

#[derive(Clone)]
struct Marker { start: bool, native_id: String, name: Option<String>, xml: String, internal: bool }
#[derive(Default)]
struct Projection { text: String, offset: usize, rank: usize, markers: Vec<(usize, usize, Marker)> }
impl Projection {
    fn append(&mut self, text: &str) -> Result<(), String> {
        self.offset = self.offset.checked_add(text.encode_utf16().count()).ok_or("DOCX_BOOKMARK_RANGE_INVALID: UTF-16 overflow")?;
        self.text.push_str(text); Ok(())
    }
    fn visit(&mut self, source: &Element, node: &Node, xml: &str, inherited: &BTreeMap<String, String>, internal_names: &HashSet<String>, code: bool) -> Result<(), String> {
        let namespaces = scope(source, inherited);
        if ["pPr", "rPr", "sdtPr", "sdtEndPr", "instrText", "del", "moveFrom", "drawing", "pict", "object", "txbxContent"].iter().any(|name| word(node, name)) { return Ok(()); }
        if word(node, "bookmarkStart") || word(node, "bookmarkEnd") {
            self.markers.push((self.offset, self.rank, marker(source, node, xml, &namespaces, internal_names, code)?)); return Ok(());
        }
        if word(node, "footnoteReference") || word(node, "endnoteReference") {
            self.rank = self.rank.checked_add(1).ok_or("DOCX_BOOKMARK_RANGE_INVALID: note rank overflow")?; return Ok(());
        }
        if word(node, "t") { return self.append(&node.text.replace("\r\n", " ").replace(['\r', '\n'], " ")); }
        if word(node, "tab") || word(node, "ptab") { return self.append("\t"); }
        if word(node, "br") || word(node, "cr") { return self.append("\n"); }
        if word(node, "noBreakHyphen") { return self.append("\u{2011}"); }
        if word(node, "softHyphen") { return self.append("\u{ad}"); }
        if word(node, "sym") {
            let fragment = complete_fragment(xml, source, &namespaces)?;
            let canonical = crate::document_format_sidecar::canonical_resource(&fragment, "w:sym")?;
            for token in duke_pages::parse::parse_run_text_tokens(&format!("<w:r>{canonical}</w:r>")) { self.append(&token.text)?; }
            return Ok(());
        }
        for (source, node) in source.children.iter().zip(&node.children) { self.visit(source, node, xml, &namespaces, internal_names, code)?; }
        Ok(())
    }
}

fn marker(source: &Element, node: &Node, xml: &str, namespaces: &BTreeMap<String, String>, internal_names: &HashSet<String>, code: bool) -> Result<Marker, String> {
    let native_id = word_attribute(node, "id").and_then(contract::normalize_native_id)
        .ok_or("DOCX_BOOKMARK_RANGE_INVALID: bookmark ID must be a bounded decimal identity")?;
    let start = word(node, "bookmarkStart"); let name = word_attribute(node, "name").map(str::to_owned);
    if start && !name.as_deref().is_some_and(contract::valid_identity) { return Err("DOCX_BOOKMARK_RANGE_INVALID: missing or oversized bookmark name".into()); }
    let internal = node.attribute_ns(contract::INTERNAL_BOOKMARK_NAMESPACE, "role").is_some()
        || name.as_ref().is_some_and(|name| internal_names.contains(name)
            || code && (name.starts_with("office_code_v1_") || name.starts_with("office_code_plain_v1_")));
    Ok(Marker { start, native_id, name, internal, xml: complete_fragment(xml, source, namespaces)? })
}

fn collect_blocks(blocks: &[DocumentBlock], inherited_note: Option<i64>, result: &mut HashMap<SourceAddress, (String, String)>) {
    for block in blocks {
        let note = block.note_id.or(inherited_note);
        if matches!(&block.details, BlockDetails::Paragraph(_)) || matches!(&block.details, BlockDetails::Raw(details) if details["kind"].as_str() == Some("paragraph")) {
            for reference in &block.source_refs { result.entry(SourceAddress::from_ref(reference, note)).or_insert_with(|| (block.id.clone(), block.content.clone())); }
        }
        collect_blocks(&block.children, note, result);
    }
}

fn story_root<'a>(source: &'a Element, node: &'a Node, story: &SourceStory<'_>) -> Option<(&'a Element, &'a Node)> {
    if story.story == "body" { return source.children.iter().zip(&node.children).find(|(_, node)| word(node, "body")); }
    if let Some(id) = story.note_id {
        return source.children.iter().zip(&node.children).find(|(_, node)| word(node, story.story)
            && word_attribute(node, "id").and_then(|value| value.parse::<i64>().ok()) == Some(id));
    }
    matches!(story.story, "header" | "footer").then_some((source, node))
}

enum Sequence<'a> { Paragraph(usize), Outer(&'a Element, &'a Node, BTreeMap<String, String>) }
fn native_sequence<'a>(source: &'a Element, node: &'a Node, inherited: &BTreeMap<String, String>, paragraphs: &mut Vec<(&'a Element, &'a Node)>, sequence: &mut Vec<Sequence<'a>>) {
    if word(node, "tr") && node.children.iter().any(|properties| word(properties, "trPr")
        && properties.children.iter().any(|change| word(change, "del"))) { return; }
    let namespaces = scope(source, inherited);
    if word(node, "p") {
        let go_back = node.children.iter().any(|node| word(node, "bookmarkStart") && word_attribute(node, "name") == Some("_GoBack"))
            && !node.children.iter().any(|node| word(node, "r") || word(node, "drawing"));
        if go_back {
            for (source, node) in source.children.iter().zip(&node.children).filter(|(_, node)| word(node, "bookmarkStart") || word(node, "bookmarkEnd")) {
                sequence.push(Sequence::Outer(source, node, scope(source, &namespaces)));
            }
        } else { let index = paragraphs.len(); paragraphs.push((source, node)); sequence.push(Sequence::Paragraph(index)); }
        return;
    }
    if word(node, "bookmarkStart") || word(node, "bookmarkEnd") { sequence.push(Sequence::Outer(source, node, namespaces)); return; }
    if ["pPr", "rPr", "sdtPr", "sdtEndPr", "trPr", "tcPr", "tblPr", "del", "moveFrom", "drawing", "pict", "object", "txbxContent"].iter().any(|name| word(node, name)) { return; }
    for (source, node) in source.children.iter().zip(&node.children) { native_sequence(source, node, &namespaces, paragraphs, sequence); }
}

struct Located { marker: Marker, endpoint: NativeBookmarkEndpoint, paragraph: usize }
fn generated_id(story: &SourceStory<'_>, id: &str) -> String {
    let key = format!("{}:{}:{:?}", story.part, story.story, story.note_id);
    let hash = key.bytes().fold(0xcbf29ce484222325u64, |hash, byte| (hash ^ u64::from(byte)).wrapping_mul(0x100000001b3));
    format!("word-bookmark-{hash:016x}-{id}")
}

pub(crate) fn restore<'a>(document: &StructuredDocument, source: &DocModel, archive: &mut ZipArchive<Cursor<&[u8]>>,
    embed_markers: impl Iterator<Item = &'a String>) -> Result<Restoration, String> {
    let source_entries = read_xml(archive, contract::BOOKMARK_SOURCE_PART)?.map(|xml| contract::read_source_xml(&xml)).transpose()?.unwrap_or_default();
    let sources = source_entries.into_iter().map(|entry| (entry.native_name.clone(), entry)).collect::<HashMap<_, _>>();
    let mut internal_names = crate::document_text_fields::read_identities(archive)?.into_keys().collect::<HashSet<_>>();
    internal_names.extend(embed_markers.cloned());
    if let Some(xml) = read_xml(archive, "customXml/office-numbering.xml")? {
        let root = chart_xml::parse(&xml)?;
        if root.name == "officeNumbering" && root.namespace.as_deref() == Some("urn:office-studio:numbering:1") && root.attrs.get("version").map(String::as_str) == Some("1") {
            if let Some(mapping) = root.children.iter().find(|node| node.name == "mapping" && node.namespace == root.namespace) {
                let mapping: Value = serde_json::from_str(&mapping.text).map_err(|error| error.to_string())?;
                for entry in mapping["paragraphs"].as_array().into_iter().flatten() { if let Some(name) = entry["bookmark"].as_str() { internal_names.insert(name.into()); } }
            }
        }
    }
    let mut blocks = HashMap::new(); collect_blocks(&document.blocks, None, &mut blocks);
    let source_stories = stories(source); let mut parts = HashMap::new(); let mut name_counts = HashMap::<String, usize>::new();
    for story in &source_stories {
        if parts.contains_key(story.part) { continue; }
        if let Some(xml) = read_xml(archive, story.part)? {
            let raw = parse_xml(&xml)?; let native = chart_xml::parse(&xml)?;
            for node in native.descendants("bookmarkStart").into_iter().filter(|node| word(node, "bookmarkStart")) {
                if let Some(name) = word_attribute(node, "name") { *name_counts.entry(name.to_lowercase()).or_default() += 1; }
            }
            parts.insert(story.part.to_owned(), (xml, raw, native));
        }
    }
    let mut result = Restoration::default(); let mut used_sources = HashSet::new(); let mut ids = HashSet::new(); let mut bytes = 0usize;
    for story in source_stories {
        let Some((xml, raw, native)) = parts.get(story.part) else { continue; };
        let part_scope = scope(raw, &BTreeMap::new());
        let Some((root, node)) = story_root(raw, native, &story) else { continue; };
        let mut raw_paragraphs = Vec::new(); let mut sequence = Vec::new();
        native_sequence(root, node, &part_scope, &mut raw_paragraphs, &mut sequence);
        if !sequence.iter().any(|item| matches!(item, Sequence::Outer(..))) && !node.descendants("bookmarkStart").iter().any(|node| word(node, "bookmarkStart")) { continue; }
        let paragraphs = collect(&story).paragraphs;
        if raw_paragraphs.len() != paragraphs.len() {
            result.unmapped.push(json!({"reason":"Native paragraph counts do not match the extracted story", "partName":story.part,"story":story.story,"noteId":story.note_id,"sourceXml":complete_fragment(xml, root, &scope(root, &part_scope))?}));
            continue;
        }
        let mut projected = Vec::new();
        for ((address, paragraph), (raw, node)) in paragraphs.iter().zip(&raw_paragraphs) {
            let prepared = (|| {
                let (block, expected) = blocks.get(address).ok_or("A native bookmark paragraph has no extracted leaf")?;
                let mut inherited = scope(raw, &part_scope);
                inherited.extend(standard_word_namespaces());
                let source_xml = paragraph.source_xml.clone().unwrap_or(complete_fragment(xml, raw, &inherited)?);
                let raw = parse_xml(&source_xml)?;
                let source_xml = complete_fragment(&source_xml, &raw, &scope(&raw, &inherited))?;
                let raw = parse_xml(&source_xml)?; let node = chart_xml::parse(&source_xml)?;
                let code = node.children.iter().find(|node| word(node, "pPr")).and_then(|node| node.children.iter().find(|node| word(node, "pStyle"))).and_then(|node| word_attribute(node, "val")) == Some("OfficeCodeBlock");
                let mut projection = Projection::default(); projection.visit(&raw, &node, &source_xml, &BTreeMap::new(), &internal_names, code)?;
                if &projection.text != expected { return Err("Native bookmark visible-text projection differs from the extracted paragraph".into()); }
                Ok::<_, String>((block.clone(), projection))
            })();
            match prepared {
                Ok(value) => projected.push(Some(value)),
                Err(reason) => {
                    if node.descendants("bookmarkStart").iter().chain(node.descendants("bookmarkEnd").iter()).any(|node| word(node, "bookmarkStart") || word(node, "bookmarkEnd")) {
                        result.unmapped.push(json!({"reason":reason,"partName":story.part,"story":story.story,"noteId":story.note_id,"sourceNodeId":address.node_id,"sourceXml":paragraph.source_xml}));
                    }
                    projected.push(None);
                }
            }
        }
        let mut located = Vec::new(); let mut previous = None;
        for (index, item) in sequence.iter().enumerate() {
            match item {
                Sequence::Paragraph(index) => {
                    previous = Some(*index);
                    if let Some((block, projection)) = &projected[*index] {
                        for (offset, rank, marker) in &projection.markers {
                            located.push(Located { marker: marker.clone(), endpoint: NativeBookmarkEndpoint { block_id:block.clone(),offset:*offset,note_reference_count:*rank }, paragraph:*index });
                        }
                    }
                }
                Sequence::Outer(raw, node, namespaces) => {
                    let next = sequence[index + 1..].iter().find_map(|item| if let Sequence::Paragraph(index) = item { Some(*index) } else { None });
                    let paragraph = next.or(previous);
                    let target = paragraph.and_then(|index| projected[index].as_ref().map(|(block, projection)| (index, block, projection)));
                    let marker = marker(raw, node, xml, namespaces, &internal_names, false)?;
                    if let Some((paragraph, block, projection)) = target {
                        located.push(Located { marker, paragraph, endpoint: NativeBookmarkEndpoint {block_id:block.clone(),offset:if next.is_some(){0}else{projection.offset},note_reference_count:if next.is_some(){0}else{projection.rank}} });
                    } else { result.unmapped.push(json!({"reason":"Native structural bookmark boundary has no current text leaf","partName":story.part,"story":story.story,"noteId":story.note_id,"sourceXml":marker.xml})); }
                }
            }
        }
        let mut pending = HashMap::<String, Located>::new(); let mut seen = HashSet::new();
        for boundary in located {
            bytes = bytes.checked_add(boundary.marker.xml.len()).filter(|bytes| *bytes <= contract::MAX_BOOKMARK_SOURCE_BYTES)
                .ok_or("DOCX_BOOKMARK_RESOURCE_LIMIT: marker provenance exceeds 16 MiB")?;
            if boundary.marker.start {
                if !seen.insert(boundary.marker.native_id.clone()) { return Err("DOCX_BOOKMARK_RANGE_INVALID: duplicate native bookmark ID in one story".into()); }
                pending.insert(boundary.marker.native_id.clone(), boundary);
            } else if let Some(start) = pending.remove(&boundary.marker.native_id) {
                if start.marker.internal { continue; }
                if (start.paragraph, start.endpoint.offset, start.endpoint.note_reference_count) > (boundary.paragraph, boundary.endpoint.offset, boundary.endpoint.note_reference_count) {
                    return Err("DOCX_BOOKMARK_RANGE_INVALID: reversed bookmark endpoints".into());
                }
                let native_name = start.marker.name.as_deref().ok_or("DOCX_BOOKMARK_RANGE_INVALID: missing bookmark name")?;
                let restored: Option<&BookmarkSourceEntry> = sources.get(native_name).filter(|_| name_counts.get(&native_name.to_lowercase()) == Some(&1));
                let id = restored.map(|entry| entry.id.clone()).unwrap_or_else(|| generated_id(&story, &start.marker.native_id));
                if !ids.insert(id.clone()) { return Err("DOCX_BOOKMARK_SOURCE_INVALID: duplicated public bookmark identity".into()); }
                if restored.is_some() { used_sources.insert(native_name.to_owned()); }
                result.bookmarks.push(NativeDocumentBookmark { id,name:restored.map(|entry|entry.name.clone()).unwrap_or_else(||native_name.into()),part_name:story.part.into(),story:story.story.into(),note_id:story.note_id,
                    native_id:start.marker.native_id,native_name:native_name.into(),start:start.endpoint,end:boundary.endpoint,start_xml:start.marker.xml,end_xml:boundary.marker.xml,metadata:restored.and_then(|entry|entry.metadata.clone()) });
                if result.bookmarks.len() > contract::MAX_BOOKMARK_COUNT { return Err("DOCX_BOOKMARK_RESOURCE_LIMIT: more than 100000 bookmarks".into()); }
            } else { result.unmapped.push(json!({"reason":"Native bookmark end has no mapped start","partName":story.part,"story":story.story,"noteId":story.note_id,"sourceXml":boundary.marker.xml})); }
        }
        for start in pending.into_values().filter(|start| !start.marker.internal) {
            result.unmapped.push(json!({"reason":"Native bookmark start has no mapped end","partName":story.part,"story":story.story,"noteId":story.note_id,"sourceXml":start.marker.xml}));
        }
    }
    if !result.unmapped.is_empty() { result.warnings.push(format!("{} native bookmark source record(s) are retained without invented editable endpoints", result.unmapped.len())); }
    for entry in sources.values().filter(|entry| !used_sources.contains(&entry.native_name)) {
        result.warnings.push(format!("Bookmark alias {:?} no longer has a unique current native name; its old range was not restored", entry.name));
    }
    Ok(result)
}
