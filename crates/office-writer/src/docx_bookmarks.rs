//! Native ranges come from the current model. The identity sidecar carries
//! aliases and properties, never text or a second authoritative range.
use std::collections::{BTreeSet, HashMap};

use office_io_common::document_bookmarks::{self as contract, BookmarkSourceEntry};
use serde::Deserialize;
use serde_json::Value;

use super::{
    NoteBundle, NoteKind, WriteContext, block_hosts::AuxiliaryContent, get,
    note_writer::NotePositions, slice_utf16, source_xml, text_fields,
};
use crate::ExportError;

#[derive(Clone, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Endpoint {
    block_id: String,
    offset: usize,
    note_reference_count: Option<usize>,
}

#[derive(Clone, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Bookmark {
    id: String,
    name: String,
    start: Endpoint,
    end: Endpoint,
    host: Option<Value>,
    hidden: Option<bool>,
    metadata: Option<Value>,
}

#[derive(Clone, Default)]
pub(super) struct Names {
    exact: HashMap<String, String>,
    folded: HashMap<String, String>,
}

impl Names {
    pub fn from_targets(targets: impl IntoIterator<Item = (String, String)>) -> Self {
        let mut names = Self::default();
        for (original, replacement) in targets {
            names
                .folded
                .insert(original.to_lowercase(), replacement.clone());
            names.exact.insert(original, replacement);
        }
        names
    }

    pub fn contains_native_name(&self, name: &str) -> bool {
        self.exact
            .values()
            .any(|value| value.eq_ignore_ascii_case(name))
    }
    pub fn target<'a>(&'a self, value: &'a str) -> &'a str {
        self.exact
            .get(value)
            .or_else(|| self.folded.get(&value.to_lowercase()))
            .map_or(value, String::as_str)
    }

    pub fn hyperlink_anchor(&self, fragment: &str) -> Result<String, ExportError> {
        // A literal percent sign is valid in imported aliases. Only decode a
        // complete URI encoding; malformed escapes remain an exact alias.
        let decoded = decode_fragment(fragment).unwrap_or_else(|| fragment.to_owned());
        Ok(self.target(&decoded).to_owned())
    }

    pub fn instruction(&self, value: &str) -> String {
        let Some((start, end, replacement)) = self.instruction_edit(value) else {
            return value.into();
        };
        let mut result = String::with_capacity(value.len() + replacement.len());
        result.push_str(&value[..start]);
        result.push_str(&replacement);
        result.push_str(&value[end..]);
        result
    }

    pub fn instruction_edit(&self, value: &str) -> Option<(usize, usize, String)> {
        let tokens = instruction_tokens(value);
        let first = tokens.first()?;
        let token = if ["REF", "PAGEREF", "NOTEREF"]
            .iter()
            .any(|name| first.value.eq_ignore_ascii_case(name))
        {
            tokens.get(1).filter(|token| !token.value.starts_with('\\'))
        } else if first.value.eq_ignore_ascii_case("HYPERLINK") {
            tokens
                .windows(2)
                .find(|pair| pair[0].value.eq_ignore_ascii_case("\\l"))
                .map(|pair| &pair[1])
        } else {
            None
        };
        let token = token?;
        let mapped = self.target(&token.value);
        if mapped == token.value {
            return None;
        }
        let replacement = if token.quoted {
            format!("\"{mapped}\"")
        } else {
            mapped.into()
        };
        Some((token.start, token.end, replacement))
    }
}

fn decode_fragment(value: &str) -> Option<String> {
    let mut result = Vec::with_capacity(value.len());
    let bytes = value.as_bytes();
    let mut index = 0;
    while index < bytes.len() {
        if bytes[index] == b'%' {
            let digits = std::str::from_utf8(bytes.get(index + 1..index + 3)?).ok()?;
            result.push(u8::from_str_radix(digits, 16).ok()?);
            index += 3;
        } else {
            result.push(bytes[index]);
            index += 1;
        }
    }
    String::from_utf8(result).ok()
}

struct Token {
    start: usize,
    end: usize,
    value: String,
    quoted: bool,
}
fn instruction_tokens(value: &str) -> Vec<Token> {
    let mut tokens = Vec::new();
    let mut at = 0;
    while at < value.len() {
        let character = value[at..].chars().next().unwrap_or(' ');
        if character.is_whitespace() {
            at += character.len_utf8();
            continue;
        }
        let start = at;
        let quoted = character == '"';
        let mut decoded = String::new();
        if quoted {
            at += 1;
            while at < value.len() {
                let character = value[at..].chars().next().unwrap_or('"');
                if character == '"' {
                    at += 1;
                    if value[at..].starts_with('"') {
                        decoded.push('"');
                        at += 1;
                        continue;
                    }
                    break;
                }
                if character == '\\' && value[at + 1..].starts_with('"') {
                    decoded.push('"');
                    at += 2;
                    continue;
                }
                decoded.push(character);
                at += character.len_utf8();
            }
        } else {
            while at < value.len() {
                let character = value[at..].chars().next().unwrap_or(' ');
                if character.is_whitespace() {
                    break;
                }
                decoded.push(character);
                at += character.len_utf8();
            }
        }
        tokens.push(Token {
            start,
            end: at,
            value: decoded,
            quoted,
        });
    }
    tokens
}

pub(super) struct Boundary {
    pub offset: usize,
    pub rank: usize,
    pub priority: u8,
    pub containing: (u8, usize, usize),
    pub order: i64,
    pub xml: String,
    owner: String,
}

struct Prepared {
    start: Endpoint,
    end: Endpoint,
    start_rank: usize,
    end_rank: usize,
    start_absolute: usize,
    end_absolute: usize,
    source: BookmarkSourceEntry,
    owner: String,
}

#[derive(Default)]
pub(super) struct Plan {
    pub names: Names,
    prepared: Vec<Prepared>,
    by_block: HashMap<String, Vec<Boundary>>,
    sources: Vec<BookmarkSourceEntry>,
}

fn error(message: impl std::fmt::Display) -> ExportError {
    ExportError::invalid(format!("DOCX_BOOKMARK_INVALID: {message}"))
}

fn source_name_reserved(name: &str) -> bool {
    let name = name.to_lowercase();
    [
        "office_field_v1_",
        "office_list_v1_",
        "office_code_v1_",
        "office_code_plain_v1_",
        "office_shape_v1_",
        "office_shape_group_v1_",
    ]
    .iter()
    .any(|prefix| name.starts_with(prefix))
}

fn imported_alias(bookmark: &Bookmark) -> bool {
    let metadata = bookmark.metadata.as_ref().unwrap_or(&Value::Null);
    let source = get(metadata, "univerBodyBookmarkSource");
    if get(metadata, "nameContract").as_str() == Some("univer")
        && get(source, "rangeType").as_u64() == Some(3)
        && get(source, "rangeId").as_str() == Some(bookmark.id.as_str())
        && get(get(source, "properties"), "bookmarkId")
            .as_str()
            .or_else(|| get(source, "rangeId").as_str())
            == Some(bookmark.name.as_str())
    {
        return true;
    }
    let source = get(metadata, "nativeBookmarkSource");
    get(metadata, "nameContract").as_str() == Some("word-native")
        && get(source, "version").as_u64() == Some(1)
        && get(source, "partName")
            .as_str()
            .is_some_and(contract::valid_identity)
        && get(source, "nativeName").as_str() == Some(bookmark.name.as_str())
        && get(source, "startXml").is_string()
        && get(source, "endXml").is_string()
}

fn host_key(
    host: Option<&Value>,
    model: &Value,
    auxiliary: &[AuxiliaryContent<'_>],
    notes: &NoteBundle,
) -> Result<String, ExportError> {
    let Some(host) = host.filter(|host| !host.is_null()) else {
        return Ok(String::new());
    };
    let identity = |name| {
        get(host, name)
            .as_str()
            .filter(|value| contract::valid_identity(value))
            .ok_or_else(|| error(format!("invalid host {name}")))
    };
    let content = match get(host, "kind").as_str() {
        Some("story") => {
            let section = identity("sectionId")?;
            let story = identity("story")?;
            if ![
                "header",
                "footer",
                "firstPageHeader",
                "firstPageFooter",
                "evenPageHeader",
                "evenPageFooter",
            ]
            .contains(&story)
            {
                return Err(error("invalid story kind"));
            }
            return Ok(format!("{section}:{story}"));
        }
        Some("note") => {
            let kind = match identity("noteKind")? {
                "footnote" => NoteKind::Footnote,
                "endnote" => NoteKind::Endnote,
                _ => return Err(error("invalid note kind")),
            };
            let id = identity("noteId")?;
            let native = notes
                .ids
                .get(&(kind, id.to_owned()))
                .ok_or_else(|| error("note host does not exist"))?;
            return Ok(format!("{}:{native}", kind.collection()));
        }
        Some("noteDecoration") => {
            let kind = identity("noteKind")?;
            let decoration = identity("decoration")?;
            if !["footnote", "endnote"].contains(&kind)
                || !["separator", "continuationSeparator", "continuationNotice"]
                    .contains(&decoration)
            {
                return Err(error("invalid note decoration host"));
            }
            let settings = get(get(model, "noteSettings"), kind);
            if let Some(index) = host.get("dormantIndex") {
                let index = index
                    .as_u64()
                    .and_then(|value| usize::try_from(value).ok())
                    .ok_or_else(|| error("invalid dormant index"))?;
                get(
                    get(get(settings, "metadata"), "officeDormantNoteDecorations"),
                    "contents",
                )
                .as_array()
                .and_then(|contents| contents.get(index))
                .ok_or_else(|| error("dormant decoration does not exist"))?
            } else {
                get(settings, decoration)
            }
        }
        _ => return Err(error("unknown bookmark host")),
    };
    auxiliary
        .iter()
        .find(|entry| std::ptr::eq(entry.content, content))
        .map(|entry| entry.key.clone())
        .ok_or_else(|| error("stored decoration has no native content owner"))
}

fn marker_xml(source: &BookmarkSourceEntry, id: u32, start: bool) -> Result<String, ExportError> {
    let metadata = source.metadata.as_ref().unwrap_or(&Value::Null);
    let current = get(metadata, "nativeBookmarkCurrentSource");
    let provenance = if current.is_null() {
        get(metadata, "nativeBookmarkSource")
    } else {
        current
    };
    let tag = if start {
        "bookmarkStart"
    } else {
        "bookmarkEnd"
    };
    let mut marker =
        if let Some(xml) = get(provenance, if start { "startXml" } else { "endXml" }).as_str() {
            let mut marker = source_xml::parse_xml(xml, true).map_err(error)?;
            source_xml::canonicalize_office_namespaces(&mut marker).map_err(error)?;
            if !marker.is_word(tag)
                || marker.content.iter().any(|content| match content {
                    source_xml::Content::Element(_) => true,
                    source_xml::Content::Text(text) => !text.trim().is_empty(),
                })
                || marker
                    .attributes
                    .iter()
                    .any(|attribute| attribute.namespace == contract::INTERNAL_BOOKMARK_NAMESPACE)
            {
                return Err(error(
                    "bookmark marker provenance is not an empty Word range marker",
                ));
            }
            marker
        } else {
            source_xml::Element::word(tag)
        };
    marker.set_word_attribute("id", id.to_string());
    if start {
        marker.set_word_attribute("name", &source.native_name);
    }
    Ok(marker.render(None))
}

impl Plan {
    pub fn prepare(
        model: &Value,
        body: &[Value],
        auxiliary: &[AuxiliaryContent<'_>],
        notes: &NoteBundle,
    ) -> Result<Self, ExportError> {
        let metadata = get(model, "metadata");
        if get(get(metadata, "nativeBookmarkSource"), "unmapped")
            .as_array()
            .is_some_and(|entries| !entries.is_empty())
        {
            return Err(error(
                "retained native bookmarks require their current story/range mapping",
            ));
        }
        let Some(collection) = metadata.get("officeBookmarks") else {
            return Ok(Self::default());
        };
        if get(collection, "version").as_u64() != Some(1) {
            return Err(error("invalid bookmark collection version"));
        }
        let bookmarks: Vec<Bookmark> =
            serde_json::from_value(get(collection, "bookmarks").clone()).map_err(error)?;
        if bookmarks.len() > contract::MAX_BOOKMARK_COUNT {
            return Err(error("bookmark count exceeds 100000"));
        }
        let mut groups = HashMap::new();
        groups.insert(String::new(), text_fields::story_paragraphs(body)?);
        for host in auxiliary {
            if groups
                .insert(
                    host.key.clone(),
                    text_fields::story_paragraphs(host.blocks)?,
                )
                .is_some()
            {
                return Err(error("duplicate native story owner"));
            }
        }
        let reserved = bookmarks
            .iter()
            .filter(|bookmark| {
                contract::valid_native_name(&bookmark.name) && !source_name_reserved(&bookmark.name)
            })
            .map(|bookmark| bookmark.name.to_lowercase())
            .collect::<BTreeSet<_>>();
        let mut used_names = BTreeSet::new();
        let mut identities = BTreeSet::new();
        let mut names = HashMap::<String, bool>::new();
        let mut result = Self::default();
        let mut generated = 1u32;
        for bookmark in &bookmarks {
            if !contract::valid_identity(&bookmark.id)
                || !contract::valid_identity(&bookmark.name)
                || !identities.insert(bookmark.id.clone())
                || bookmark
                    .metadata
                    .as_ref()
                    .is_some_and(|value| !value.is_object())
                || bookmark
                    .hidden
                    .is_some_and(|hidden| hidden != bookmark.name.starts_with('_'))
            {
                return Err(error("invalid bookmark identity/properties"));
            }
            let imported = imported_alias(bookmark);
            if !imported && !contract::valid_native_name(&bookmark.name) {
                return Err(error("authored bookmark name is invalid"));
            }
            let folded = bookmark.name.to_lowercase();
            if names
                .get(&folded)
                .is_some_and(|previous| !previous || !imported)
            {
                return Err(error("duplicate authored bookmark name"));
            }
            names.insert(folded.clone(), imported);
            let native_name = if contract::valid_native_name(&bookmark.name)
                && !source_name_reserved(&bookmark.name)
                && used_names.insert(folded)
            {
                bookmark.name.clone()
            } else {
                loop {
                    let name = format!("office_bookmark_v1_{generated:08x}");
                    generated = generated
                        .checked_add(1)
                        .ok_or_else(|| error("native name allocation overflow"))?;
                    if !reserved.contains(&name) && used_names.insert(name.to_lowercase()) {
                        break name;
                    }
                }
            };
            let key = host_key(bookmark.host.as_ref(), model, auxiliary, notes)?;
            let paragraphs = groups.get(&key).ok_or_else(|| {
                error(format!("stored host {key:?} has no native paragraph group"))
            })?;
            let endpoint = |endpoint: &Endpoint| -> Result<(usize, usize, usize), ExportError> {
                if !contract::valid_identity(&endpoint.block_id) {
                    return Err(error("invalid endpoint paragraph"));
                }
                let paragraph = paragraphs
                    .iter()
                    .find(|paragraph| paragraph.id == endpoint.block_id)
                    .ok_or_else(|| error("bookmark endpoint is outside its own story"))?;
                if slice_utf16(&paragraph.text, endpoint.offset, endpoint.offset).is_none() {
                    return Err(error("endpoint exceeds text or splits a UTF-16 surrogate"));
                }
                let positions = NotePositions::from_runs(
                    get(paragraph.block, "runs")
                        .as_array()
                        .map_or(&[], Vec::as_slice),
                )?;
                let rank =
                    positions.boundary_rank(endpoint.offset, endpoint.note_reference_count)?;
                let absolute = paragraph
                    .absolute
                    .checked_add(endpoint.offset)
                    .ok_or_else(|| error("endpoint index overflow"))?;
                Ok((absolute, endpoint.offset, rank))
            };
            let start = endpoint(&bookmark.start)?;
            let end = endpoint(&bookmark.end)?;
            if (start.0, start.2) > (end.0, end.2) {
                return Err(error("reversed bookmark range"));
            }
            let owner = if key.is_empty() {
                "word/document.xml"
            } else if key.starts_with("footnotes:") {
                "word/footnotes.xml"
            } else if key.starts_with("endnotes:") {
                "word/endnotes.xml"
            } else if key.ends_with("Footer") || key.ends_with(":footer") {
                "word/footer"
            } else {
                "word/header"
            };
            result.prepared.push(Prepared {
                start: bookmark.start.clone(),
                end: bookmark.end.clone(),
                start_rank: start.2,
                end_rank: end.2,
                start_absolute: start.0,
                end_absolute: end.0,
                owner: owner.into(),
                source: BookmarkSourceEntry {
                    id: bookmark.id.clone(),
                    name: bookmark.name.clone(),
                    native_name,
                    metadata: bookmark.metadata.clone(),
                },
            });
        }
        // IDs outrank aliases even when an imported alias equals another ID.
        for bookmark in &result.prepared {
            result.names.exact.insert(
                bookmark.source.id.clone(),
                bookmark.source.native_name.clone(),
            );
        }
        for bookmark in &result.prepared {
            result
                .names
                .exact
                .entry(bookmark.source.name.clone())
                .or_insert_with(|| bookmark.source.native_name.clone());
            if get(
                bookmark.source.metadata.as_ref().unwrap_or(&Value::Null),
                "nameContract",
            )
            .as_str()
                != Some("univer")
            {
                result
                    .names
                    .folded
                    .entry(bookmark.source.name.to_lowercase())
                    .or_insert_with(|| bookmark.source.native_name.clone());
            }
        }
        contract::validate_source_entries(
            &result
                .prepared
                .iter()
                .map(|bookmark| bookmark.source.clone())
                .collect::<Vec<_>>(),
        )
        .map_err(error)?;
        Ok(result)
    }

    pub fn allocate(&mut self, next: &mut u32) -> Result<(), ExportError> {
        for bookmark in std::mem::take(&mut self.prepared) {
            let id = *next;
            *next = id
                .checked_add(1)
                .ok_or_else(|| error("numeric ID allocation overflow"))?;
            let start_xml = marker_xml(&bookmark.source, id, true)?;
            let end_xml = marker_xml(&bookmark.source, id, false)?;
            let same_paragraph = bookmark.start.block_id == bookmark.end.block_id;
            let point = same_paragraph
                && (bookmark.start.offset, bookmark.start_rank)
                    == (bookmark.end.offset, bookmark.end_rank);
            if point {
                self.by_block
                    .entry(bookmark.start.block_id.clone())
                    .or_default()
                    .push(Boundary {
                        offset: bookmark.start.offset,
                        rank: bookmark.start_rank,
                        priority: 1,
                        containing: (0, 0, 0),
                        order: i64::from(id),
                        xml: format!("{start_xml}{end_xml}"),
                        owner: bookmark.owner.clone(),
                    });
            } else {
                self.by_block
                    .entry(bookmark.start.block_id.clone())
                    .or_default()
                    .push(Boundary {
                        offset: bookmark.start.offset,
                        rank: bookmark.start_rank,
                        priority: 2,
                        containing: (
                            u8::from(!same_paragraph),
                            bookmark.end_absolute,
                            bookmark.end_rank,
                        ),
                        order: i64::from(id),
                        xml: start_xml,
                        owner: bookmark.owner.clone(),
                    });
                self.by_block
                    .entry(bookmark.end.block_id.clone())
                    .or_default()
                    .push(Boundary {
                        offset: bookmark.end.offset,
                        rank: bookmark.end_rank,
                        priority: 0,
                        containing: (
                            u8::from(same_paragraph),
                            bookmark.start_absolute,
                            bookmark.start_rank,
                        ),
                        order: -i64::from(id),
                        xml: end_xml,
                        owner: bookmark.owner,
                    });
            }
            self.sources.push(bookmark.source);
        }
        Ok(())
    }

    pub fn take_boundaries(
        &mut self,
        block: &str,
        owner: &str,
    ) -> Result<Vec<Boundary>, ExportError> {
        let boundaries = self.by_block.remove(block).unwrap_or_default();
        if boundaries.iter().any(|boundary| {
            if boundary.owner == "word/header" || boundary.owner == "word/footer" {
                !owner.starts_with(&boundary.owner) || !owner.ends_with(".xml")
            } else {
                boundary.owner != owner
            }
        }) {
            return Err(error("native bookmark paragraph owner changed"));
        }
        Ok(boundaries)
    }

    pub fn write_sources(&self, context: &mut WriteContext<'_>) -> Result<(), ExportError> {
        if !self.prepared.is_empty() || !self.by_block.is_empty() {
            return Err(error(
                "bookmark endpoints were not consumed by native paragraphs",
            ));
        }
        if self.sources.is_empty() {
            return Ok(());
        }
        let xml = contract::write_source_xml(&self.sources).map_err(error)?;
        context
            .package
            .add_xml(contract::BOOKMARK_SOURCE_PART, "application/xml", xml)?;
        context.with_relationship_owner("word/document.xml", |context| {
            context
                .relationship(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml",
                    "../customXml/office-bookmarks.xml",
                    false,
                )
                .map(|_| ())
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;
    use std::io::{Cursor, Read};
    use zip::ZipArchive;

    fn model(bookmarks: Value) -> Value {
        json!({"kind":"document","name":"Bookmarks","blocks":[
            {"id":"first","type":"paragraph","runs":[{"id":"a","text":"A😀B"}]},
            {"id":"last","type":"paragraph","runs":[{"id":"b","text":"CD"}]}],
            "metadata":{"officeBookmarks":{"version":1,"bookmarks":bookmarks}}})
    }
    fn bookmark(id: &str, name: &str) -> Value {
        json!({"id":id,"name":name,"start":{"blockId":"first","offset":1},"end":{"blockId":"last","offset":1}})
    }
    fn part(bytes: &[u8], name: &str) -> String {
        let mut archive = ZipArchive::new(Cursor::new(bytes)).unwrap();
        let mut text = String::new();
        archive
            .by_name(name)
            .unwrap()
            .read_to_string(&mut text)
            .unwrap();
        text
    }

    // Drafts are deliberately unrun until the complete implementation gate.
    #[test]
    fn cross_paragraph_ranges_are_current_native_markers_and_identity_properties() {
        let document = model(json!([bookmark("public-id", "Target")]));
        let (bytes, _) = crate::export_docx_bytes(&document.to_string()).unwrap();
        let xml = part(&bytes, "word/document.xml");
        assert!(xml.find("bookmarkStart").unwrap() < xml.find("😀B").unwrap());
        assert!(xml.find("bookmarkEnd").unwrap() > xml.find(">C</w:t>").unwrap());
        let aliases =
            contract::read_source_xml(&part(&bytes, contract::BOOKMARK_SOURCE_PART)).unwrap();
        assert_eq!(aliases[0].id, "public-id");
        assert_eq!(aliases[0].native_name, "Target");
        assert!(!part(&bytes, contract::BOOKMARK_SOURCE_PART).contains("blockId"));
    }

    #[test]
    fn invalid_surrogates_reversed_ranges_and_unknown_endpoint_fields_are_rejected() {
        for patch in [
            json!({"blockId":"first","offset":2}),
            json!({"blockId":"missing","offset":0}),
            json!({"blockId":"first","offset":1,"oldText":"forbidden"}),
        ] {
            let mut entry = bookmark("id", "Target");
            entry["start"] = patch;
            assert!(crate::export_docx_bytes(&model(json!([entry])).to_string()).is_err());
        }
        let mut entry = bookmark("id", "Target");
        entry["start"] = json!({"blockId":"last","offset":1});
        entry["end"] = json!({"blockId":"first","offset":0});
        assert!(crate::export_docx_bytes(&model(json!([entry])).to_string()).is_err());
    }

    #[test]
    fn proxy_names_update_internal_links_ref_family_and_hyperlink_switch() {
        let mut entry = bookmark("book/id", "alias with spaces");
        entry["metadata"] = json!({"nameContract":"univer","univerBodyBookmarkSource":{"rangeType":3,"rangeId":"book/id","properties":{"bookmarkId":"alias with spaces"}}});
        let document = model(json!([entry]));
        let notes = NoteBundle {
            footnotes: vec![],
            endnotes: vec![],
            ids: HashMap::new(),
            orphaned: vec![],
            reference_properties: HashMap::new(),
        };
        let plan = Plan::prepare(
            &document,
            document["blocks"].as_array().unwrap(),
            &[],
            &notes,
        )
        .unwrap();
        let native = plan.names.target("book/id");
        assert_eq!(plan.names.hyperlink_anchor("book%2Fid").unwrap(), native);
        assert_eq!(
            plan.names
                .instruction(" PAGEREF \"alias with spaces\" \\h "),
            format!(" PAGEREF \"{native}\" \\h ")
        );
        assert_eq!(
            plan.names
                .instruction("HYPERLINK \"https://example.test\" \\l \"book/id\""),
            format!("HYPERLINK \"https://example.test\" \\l \"{native}\"")
        );
        assert_eq!(
            plan.names
                .instruction("IF 1 = 1 \"REF book/id\" \"literal\""),
            "IF 1 = 1 \"REF book/id\" \"literal\""
        );
    }

    #[test]
    fn zero_length_note_ranks_and_equal_range_closure_have_stable_order() {
        let mut document = model(json!([]));
        document["blocks"][0]["runs"] = json!([{"id":"r","text":"A"},{"id":"note","text":"","footnoteId":"n"},{"id":"s","text":"B"}]);
        document["footnotes"] = json!({"n":{"content":{"text":"note"}}});
        let mut first = bookmark("one", "One");
        first["start"] = json!({"blockId":"first","offset":1,"noteReferenceCount":0});
        first["end"] = json!({"blockId":"first","offset":1,"noteReferenceCount":1});
        let mut second = first.clone();
        second["id"] = json!("two");
        second["name"] = json!("Two");
        document["metadata"]["officeBookmarks"]["bookmarks"] = json!([first, second]);
        let (bytes, _) = crate::export_docx_bytes(&document.to_string()).unwrap();
        let xml = part(&bytes, "word/document.xml");
        let start_one = xml.find("w:name=\"One\"").unwrap();
        let start_two = xml.find("w:name=\"Two\"").unwrap();
        let note = xml.find("<w:footnoteReference").unwrap();
        assert!(start_one < start_two && start_two < note);
        let endings = xml[note..]
            .match_indices("<w:bookmarkEnd")
            .collect::<Vec<_>>();
        assert_eq!(endings.len(), 2);
    }

    #[test]
    fn marker_attributes_are_preserved_but_current_ids_and_aliases_replace_provenance() {
        let source = BookmarkSourceEntry {
            id: "id".into(),
            name: "New".into(),
            native_name: "New".into(),
            metadata: Some(
                json!({"nativeBookmarkCurrentSource":{"startXml":"<q:bookmarkStart xmlns:q=\"http://purl.oclc.org/ooxml/wordprocessingml/main\" xmlns:x=\"urn:example\" q:id=\"99\" q:name=\"Old\" q:colFirst=\"0\" q:colLast=\"1\" x:flag=\"yes\"/>","endXml":"<w:bookmarkEnd xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:id=\"99\"/>"}}),
            ),
        };
        let xml = marker_xml(&source, 7, true).unwrap();
        let root = source_xml::parse_xml(&xml, true).unwrap();
        assert_eq!(root.attribute("id"), Some("7"));
        assert_eq!(root.attribute("name"), Some("New"));
        assert_eq!(root.attribute("colFirst"), Some("0"));
        assert!(xml.contains("flag=\"yes\""));
        assert!(xml.contains("urn:example"));
    }
}
