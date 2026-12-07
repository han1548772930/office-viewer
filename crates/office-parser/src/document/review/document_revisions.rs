//! Native Word tracked changes and review protection, projected through the DOCX reader.

use std::collections::BTreeMap;

use duke_pages::{DocumentRevision, OoxmlPackage, relationship_target};
use office_io_common::conditional_format_xml;
use serde::Serialize;

#[path = "document_revision_boundaries.rs"]
mod boundaries;

const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const STRICT_WORD: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
const MAX_REVISIONS: usize = 20_000;
const WORD_NAMESPACES: [&str; 2] = [WORD, STRICT_WORD];
// ONLYOFFICE core 17bd0351: DocxFormat/Settings/Settings.cpp, CDocProtect.
// Retain the actual attribute spelling, including both credential families.
const PROTECTION_ATTRIBUTES: [&str; 20] = [
    "edit",
    "enforcement",
    "formatting",
    "algorithmName",
    "hashValue",
    "saltValue",
    "spinCount",
    "cryptProviderType",
    "cryptAlgorithmClass",
    "cryptAlgorithmType",
    "cryptAlgorithmSid",
    "cryptSpinCount",
    "cryptProvider",
    "algIdExt",
    "algIdEx",
    "algIdExtSource",
    "cryptProviderTypeExt",
    "cryptProviderTypeExtSource",
    "hash",
    "salt",
];

/// Optional display provenance for new comparison revisions. These are file
/// properties, never authorization or the stable identity of an editor.
#[derive(Debug, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
pub struct DocumentAuthorProperties {
    #[serde(skip_serializing_if = "Option::is_none")]
    creator: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    last_modified_by: Option<String>,
}

pub(crate) fn author_properties(package: &OoxmlPackage) -> Option<DocumentAuthorProperties> {
    const CORE: &str = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
    const DUBLIN_CORE: &str = "http://purl.org/dc/elements/1.1/";
    let name = relationship_target(package, "", "core-properties")?;
    let xml = &package.parts.get(&name)?.content;
    if xml.len() > 64 * 1024 {
        return None;
    }
    let root = conditional_format_xml::parse(xml).ok()?;
    if !root.is(CORE, "coreProperties") {
        return None;
    }
    let person = |namespace, key| {
        let mut nodes = root.children.iter().filter(|node| node.is(namespace, key));
        let node = nodes.next()?;
        let value = node.text.trim();
        (nodes.next().is_none()
            && node.children.is_empty()
            && !value.is_empty()
            && value.len() <= 1024
            && !value.chars().any(char::is_control))
        .then(|| value.to_owned())
    };
    let creator = person(DUBLIN_CORE, "creator");
    let last_modified_by = person(CORE, "lastModifiedBy");
    (creator.is_some() || last_modified_by.is_some()).then_some(DocumentAuthorProperties {
        creator,
        last_modified_by,
    })
}

#[derive(Debug, Default)]
struct ReviewSettings {
    tracking: bool,
    protection: Option<BTreeMap<&'static str, String>>,
}

/// The native source normalized into editable or retained revisions in the frontend.
#[derive(Debug, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
pub struct DocumentRevisionPayload {
    version: u8,
    tracking: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    protection: Option<BTreeMap<&'static str, String>>,
    revisions: Vec<DocumentRevision>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    boundaries: Vec<boundaries::RevisionBoundary>,
}

pub(crate) fn read(
    revisions: Vec<DocumentRevision>,
    settings: Option<&str>,
) -> Result<Option<DocumentRevisionPayload>, String> {
    if revisions.len() > MAX_REVISIONS {
        return Err("DOCX_REVISION_LIMIT: too many pending tracked changes".into());
    }
    let settings = settings
        .filter(|xml| xml.contains("trackRevisions") || xml.contains("documentProtection"))
        .map(read_settings)
        .transpose()?
        .unwrap_or_default();
    Ok(
        (settings.tracking || settings.protection.is_some() || !revisions.is_empty()).then_some(
            DocumentRevisionPayload {
                version: 1,
                tracking: settings.tracking,
                protection: settings.protection,
                revisions,
                boundaries: Vec::new(),
            },
        ),
    )
}

pub(crate) fn annotate_boundaries(
    payload: &mut Option<DocumentRevisionPayload>,
    model: &duke_pages::DocModel,
    restored: &duke_pages::StructuredDocument,
    native_notes: &crate::document_notes::NativeNotes,
) -> Result<(), String> {
    if let Some(payload) = payload {
        payload.boundaries =
            boundaries::collect(&payload.revisions, model, restored, native_notes)?;
    }
    Ok(())
}

fn read_settings(source: &str) -> Result<ReviewSettings, String> {
    let root = conditional_format_xml::parse(source)?;
    if !WORD_NAMESPACES
        .iter()
        .any(|namespace| root.is(namespace, "settings"))
    {
        return Err("DOCX_REVISION_SETTINGS: invalid Word settings root".into());
    }
    let mut settings = ReviewSettings::default();
    let mut has_tracking = false;
    for node in &root.children {
        if !WORD_NAMESPACES.contains(&node.namespace.as_str()) {
            continue;
        }
        let attribute = |name| node.attribute_ns(&node.namespace, name);
        match node.name.as_str() {
            "trackRevisions" => {
                if std::mem::replace(&mut has_tracking, true) {
                    return Err("DOCX_REVISION_SETTINGS: duplicate trackRevisions setting".into());
                }
                settings.tracking = match attribute("val") {
                    None | Some("true" | "1" | "on") => true,
                    Some("false" | "0" | "off") => false,
                    Some(_) => {
                        return Err("DOCX_REVISION_SETTINGS: invalid trackRevisions value".into());
                    }
                };
            }
            "documentProtection" => {
                if settings.protection.is_some() {
                    return Err(
                        "DOCX_REVISION_SETTINGS: duplicate documentProtection setting".into(),
                    );
                }
                let mut attrs = BTreeMap::new();
                for name in PROTECTION_ATTRIBUTES {
                    if let Some(value) = attribute(name) {
                        if value.len() > 4096
                            || matches!(name, "enforcement" | "formatting")
                                && !matches!(value, "false" | "0" | "off" | "true" | "1" | "on")
                        {
                            return Err(format!(
                                "DOCX_REVISION_SETTINGS: invalid documentProtection {name}"
                            ));
                        }
                        attrs.insert(name, value.into());
                    }
                }
                settings.protection = Some(attrs);
            }
            _ => {}
        }
    }
    Ok(settings)
}

#[cfg(test)]
#[path = "../notes/document_note_revision_roundtrip_tests.rs"]
mod note_roundtrip_tests;

#[cfg(test)]
mod tests {
    use std::io::{Cursor, Read};

    use serde_json::{Value, json};
    use zip::ZipArchive;

    use super::*;

    fn tracking_setting(source: &str) -> Result<bool, String> {
        Ok(read_settings(source)?.tracking)
    }

    #[test]
    fn comparison_author_comes_from_the_related_word_core_properties() {
        let model = json!({"kind": "document", "name": "comparison-author", "blocks": [{
            "id": "p", "type": "paragraph", "runs": [{ "text": "Revised text" }]
        }], "metadata": { "creator": "Rae & Mira" }});
        let (bytes, _) = office_writer::export_docx_bytes(&model.to_string())
            .expect("writer includes a related DOCX core properties part");
        let reopened = super::super::parse_office_bytes(&bytes, "comparison-author.docx")
            .expect("read DOCX core author through the production parser");
        let envelope = serde_json::to_value(reopened).expect("author provenance can serialize");
        assert_eq!(
            envelope["payload"]["data"]["documentAuthorProperties"],
            json!({"creator":"Rae & Mira", "lastModifiedBy":"Rae & Mira"}),
            "the file author is part of the normalized provenance even without tracked changes"
        );
    }

    #[test]
    fn native_review_protection_is_not_the_document_tracking_flag() {
        let source = format!(
            r#"<w:settings xmlns:w="{STRICT_WORD}" xmlns:e="urn:unrelated"><w:documentProtection w:edit="trackedChanges" w:enforcement="1" w:algorithmName="SHA-512" w:spinCount="4" w:hashValue="AQID" w:saltValue="BAUG" e:enforcement="0"/></w:settings>"#
        );
        let input = read(Vec::new(), Some(&source))
            .expect("well-formed Strict settings")
            .expect("protection alone needs a parser payload");
        assert!(
            !input.tracking,
            "requirement is separate from global tracking"
        );
        let protection = input.protection.expect("native protection attributes");
        assert_eq!(protection.get("enforcement").map(String::as_str), Some("1"));
        assert_eq!(
            protection.get("hashValue").map(String::as_str),
            Some("AQID")
        );

        for settings in [
            json!({"edit": "trackedChanges", "enforcement": "1", "algorithmName": "SHA-512", "spinCount": "4", "hashValue": "AQID", "saltValue": "BAUG"}),
            json!({"edit": "trackedChanges", "enforcement": "off", "cryptProviderType": "rsaAES", "cryptAlgorithmSid": "14", "cryptSpinCount": "100000", "hash": "AQID", "salt": "BAUG"}),
            json!({"edit": "readOnly", "enforcement": "1"}),
            json!({"edit": "comments", "enforcement": "true"}),
            json!({"edit": "forms", "enforcement": "1", "formatting": "0"}),
            json!({"edit": "forms", "enforcement": "0"}),
            json!({"edit": "forms", "formatting": "0", "cryptProvider": "Publisher & Co."}),
        ] {
            let model = json!({"kind": "document", "name": "native-review-protection", "blocks": [{
                "id": "p", "type": "paragraph", "runs": [{ "text": "Existing draft" }]
            }], "metadata": { "documentReviewProtection": settings.clone() } });
            let (bytes, _) = office_writer::export_docx_bytes(&model.to_string())
                .expect("protection should generate a native settings part and relationship");
            let reopened =
                super::super::parse_office_bytes(&bytes, "native-review-protection.docx")
                    .expect("the production parser should reopen the written DOCX");
            let envelope = serde_json::to_value(reopened).expect("parsed payload should serialize");
            let review = &envelope["payload"]["data"]["documentRevisions"];
            assert_eq!(
                review["tracking"], false,
                "protection must not rewrite tracking"
            );
            assert_eq!(
                review["protection"], settings,
                "retain both credential families and other modes"
            );
        }

        let duplicated = format!(
            r#"<w:settings xmlns:w="{WORD}"><w:documentProtection/><w:documentProtection/></w:settings>"#
        );
        assert!(
            read_settings(&duplicated).is_err(),
            "ambiguous Word protection must not be ignored"
        );
    }

    #[test]
    fn native_run_revisions_preserve_text_author_ranges_and_settings_after_reopen() {
        let model = json!({
            "kind": "document", "name": "revision-roundtrip", "blocks": [{
                "id": "p", "type": "paragraph", "runs": [{ "text": "A🙂\t\u{2028}C" }]
            }], "metadata": { "documentRevisions": {
                "version": 1, "tracking": true, "changes": [{
                    "id": "removed", "blockId": "p", "kind": "deletion", "author": "Mira & Ren",
                    "date": "2026-12-04T01:02:00Z", "startOffset": 1, "endOffset": 1,
                    "runs": [{ "text": "B <&\t\nD", "bold": true }]
                }, {
                    "id": "added", "blockId": "p", "kind": "insertion", "author": "Jo",
                    "startOffset": 1, "endOffset": 5
                }], "unresolved": []
            } }
        });
        let (bytes, _) = office_writer::export_docx_bytes(&model.to_string())
            .expect("supported native revisions should export");
        let mut zip = ZipArchive::new(Cursor::new(&bytes)).expect("DOCX should be a ZIP package");
        let mut xml = String::new();
        zip.by_name("word/document.xml")
            .expect("main part")
            .read_to_string(&mut xml)
            .expect("main part is UTF-8 XML");
        assert!(
            xml.contains("<w:delText xml:space=\"preserve\">B &lt;&amp;</w:delText>"),
            "deleted text must not be written as current w:t content"
        );
        assert!(
            xml.contains("<w:ins ") && xml.contains("<w:b/>"),
            "native insertion and deletion formatting should remain in the package"
        );
        let deleted = xml
            .split_once("<w:del ")
            .and_then(|(_, tail)| tail.split_once("</w:del>"))
            .expect("the package must contain a native deletion")
            .0;
        assert!(
            deleted.contains("<w:tab/>")
                && deleted.contains("<w:br/>")
                && !deleted.contains("<w:t "),
            "deletion uses native tab and break elements without a current text tag"
        );
        let parsed = super::super::parse_office_bytes(&bytes, "revision-roundtrip.docx")
            .expect("the production parser should reopen the written DOCX");
        let envelope = serde_json::to_value(parsed).expect("parser envelope should serialize");
        let payload = &envelope["payload"]["data"];
        assert!(
            payload["blocks"]
                .as_array()
                .expect("document blocks")
                .iter()
                .any(|block| block["content"] == "A🙂\t\nC"),
            "current body text must never include the pending deletion"
        );
        let state = &payload["documentRevisions"];
        assert_eq!(state["tracking"], true);
        let changes = state["revisions"]
            .as_array()
            .expect("tracked changes should be extracted");
        let find = |kind: &str| -> &Value {
            changes
                .iter()
                .find(|change| change["kind"] == kind)
                .expect("tracked kind should reopen")
        };
        let removed = find("deletion");
        assert_eq!(removed["text"], "B <&\t\nD");
        assert_eq!(removed["author"], "Mira & Ren");
        assert_eq!(removed["date"], "2026-12-04T01:02:00Z");
        assert_eq!(removed["sourceRefs"][0]["start"], 1);
        assert_eq!(removed["sourceRefs"][0]["end"], 1);
        let added = find("insertion");
        assert_eq!(added["text"], "🙂\t\n");
        assert_eq!(added["sourceRefs"][0]["start"], 1);
        assert_eq!(added["sourceRefs"][0]["end"], 5);
    }

    #[test]
    fn tracked_cell_text_has_a_body_paragraph_coordinate_after_docx_roundtrip() {
        let model = json!({"kind": "document", "name": "revision-table", "blocks": [
            {"id": "body", "type": "paragraph", "runs": [{"text": "Heading"}]},
            {"id": "table", "type": "table", "runs": [], "metadata": {"table": {
                "rows": [{"id": "r", "cells": [
                    {"id": "left", "columnIndex": 0, "rowSpan": 1, "colSpan": 1, "style": {}, "blocks": [
                        {"id": "left-paragraph", "type": "paragraph", "runs": [{"text": "Left"}]}
                    ]},
                    {"id": "right", "columnIndex": 1, "rowSpan": 1, "colSpan": 1, "style": {}, "blocks": [
                        {"id": "right-paragraph", "type": "paragraph", "runs": [{"text": "Right new"}]}
                    ]}
                ]}]
            }}}
        ], "metadata": {"documentRevisions": {"version": 1, "tracking": false, "unresolved": [], "changes": [
            {"id": "before", "blockId": "right-paragraph", "kind": "deletion", "author": "Mira", "startOffset": 6, "endOffset": 6,
             "runs": [{"text": "old"}]},
            {"id": "after", "blockId": "right-paragraph", "kind": "insertion", "author": "Mira", "startOffset": 6, "endOffset": 9}
        ]}}});
        let (bytes, _) = office_writer::export_docx_bytes(&model.to_string())
            .expect("the writer can serialize revisions inside a cell paragraph");
        let reopened = super::super::parse_office_bytes(&bytes, "revision-table.docx")
            .expect("the production reader can reopen the changed table");
        let envelope = serde_json::to_value(reopened).expect("parser envelope should serialize");
        let data = &envelope["payload"]["data"];
        let find = |kind: &str| {
            data["documentRevisions"]["revisions"]
                .as_array()
                .expect("native revisions")
                .iter()
                .find(|change| change["kind"] == kind)
                .expect("native revision kind")
        };
        let added = find("insertion");
        let removed = find("deletion");
        let target = &added["sourceRefs"][0];
        assert_eq!(target["story"], "body");
        assert_eq!(target["nodeId"], removed["sourceRefs"][0]["nodeId"]);
        assert_eq!(target["start"], 6);
        assert_eq!(target["end"], 9);
        assert_eq!(added["text"], "new");
        assert_eq!(removed["text"], "old");
        fn has_paragraph(block: &Value, id: &Value) -> bool {
            (&block["id"] == id && block["content"] == "Right new")
                || block["children"]
                    .as_array()
                    .into_iter()
                    .flatten()
                    .any(|child| has_paragraph(child, id))
        }
        assert!(
            data["blocks"]
                .as_array()
                .expect("native blocks")
                .iter()
                .any(|block| has_paragraph(block, &target["nodeId"])),
            "the native revision coordinate points into the reconstructed cell paragraph"
        );
    }

    #[test]
    fn header_inline_and_whole_paragraph_revisions_reopen_in_their_native_story() {
        let model = json!({ "kind": "document", "name": "story-revisions", "blocks": [{ "id": "body", "type": "paragraph", "runs": [{ "text": "Body" }] }],
            "sectionHeaderFooters": { "first": { "header": "Cover\nAdded\nEnd 🙂", "storyContent": { "header": { "runs": [], "paragraphs": [], "blocks": [
                { "id": "cover", "type": "paragraph", "runs": [{ "text": "Cover" }] },
                { "id": "added", "type": "paragraph", "runs": [{ "text": "Added" }] },
                { "id": "end", "type": "paragraph", "runs": [{ "text": "End 🙂" }] }
            ] } } } }, "metadata": { "documentRevisions": { "version": 1, "tracking": false, "unresolved": [], "changes": [
                { "id": "emoji", "kind": "insertion", "blockId": "end", "startOffset": 4, "endOffset": 6, "author": "Mira" }
            ], "paragraphs": [
                { "id": "new-paragraph", "kind": "insertion", "blockId": "added", "author": "Rae" },
                { "id": "old-paragraph", "kind": "deletion", "beforeBlockId": "cover", "author": "Ren", "block": {
                    "id": "retired", "type": "paragraph", "runs": [{ "text": "Retired" }]
                } }
            ] } } });
        let (bytes, _) = office_writer::export_docx_bytes(&model.to_string())
            .expect("all revision owners are in a real header");
        let parsed = super::super::parse_office_bytes(&bytes, "story-revisions.docx")
            .expect("production DOCX reader");
        let envelope = serde_json::to_value(parsed).expect("parser DTO");
        let revisions = envelope["payload"]["data"]["documentRevisions"]["revisions"]
            .as_array()
            .expect("native story revisions");
        assert_eq!(
            revisions.len(),
            5,
            "two mark/run pairs and one inline insertion"
        );
        for revision in revisions {
            assert_eq!(
                revision["sourceRefs"][0]["story"], "header",
                "story ownership cannot collapse into body coordinates"
            );
            assert_eq!(
                revision["sourceRefs"][0]["partName"], "word/header1.xml",
                "native package ownership survives writing"
            );
        }
        let emoji = revisions
            .iter()
            .find(|revision| revision["author"] == "Mira")
            .expect("inline insertion");
        assert_eq!(
            emoji["text"], "🙂",
            "UTF-16 offsets preserve the complete scalar"
        );
        assert_eq!(
            emoji["sourceRefs"][0]["start"], 4,
            "native offset before the surrogate pair"
        );
        assert_eq!(
            emoji["sourceRefs"][0]["end"], 6,
            "native offset after the surrogate pair"
        );
    }

    #[test]
    fn whole_paragraph_markup_has_distinct_mark_and_run_owners_after_docx_reopen() {
        let model = json!({"kind": "document", "name": "paragraph-revisions", "blocks": [
            {"id": "cover", "type": "paragraph", "runs": [{"text": "Cover"}]},
            {"id": "added", "type": "paragraph", "runs": [{"text": "Inserted 🙂"}]},
            {"id": "blank", "type": "paragraph", "runs": [{"text": ""}]},
            {"id": "end", "type": "paragraph", "runs": [{"text": "End"}]}
        ], "metadata": {"documentRevisions": {"version": 1, "tracking": false, "changes": [], "unresolved": [], "paragraphs": [
            {"id": "removed-revision", "kind": "deletion", "author": "Alice", "date": "2026-12-05T00:00:00Z", "beforeBlockId": "cover",
             "block": {"id": "removed", "type": "paragraph", "style": {"align": "center"},
                       "runs": [{"text": "Retired 🙂", "bold": true}]}},
            {"id": "added-revision", "kind": "insertion", "author": "Rae", "blockId": "added"},
            {"id": "blank-revision", "kind": "insertion", "author": "Rae", "blockId": "blank"}
        ]}}});
        let (bytes, _) = office_writer::export_docx_bytes(&model.to_string())
            .expect("whole tracked paragraphs can be written");
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).expect("valid ZIP");
        let mut xml = String::new();
        archive
            .by_name("word/document.xml")
            .expect("body part")
            .read_to_string(&mut xml)
            .expect("body XML");
        assert!(xml.contains("<w:delText xml:space=\"preserve\">Retired 🙂</w:delText>"));
        let reopened = super::super::parse_office_bytes(&bytes, "paragraph-revisions.docx")
            .expect("native paragraph revisions can be read");
        let envelope = serde_json::to_value(reopened).expect("parser envelope should serialize");
        let data = &envelope["payload"]["data"];
        let revisions = data["documentRevisions"]["revisions"]
            .as_array()
            .expect("native revisions");
        assert_eq!(
            revisions.len(),
            5,
            "three native marks and two text wrappers"
        );
        for (author, kind, captured) in [
            ("Alice", "deletion", "Retired 🙂"),
            ("Rae", "insertion", "Inserted 🙂"),
        ] {
            let text = revisions
                .iter()
                .find(|entry| entry["scope"] == "text" && entry["text"] == captured)
                .expect("whole text wrapper");
            let ref_id = &text["sourceRefs"][0]["nodeId"];
            let mark = revisions
                .iter()
                .find(|entry| {
                    entry["scope"] == "paragraph_mark"
                        && &entry["sourceRefs"][0]["nodeId"] == ref_id
                })
                .expect("separate mark on same paragraph");
            assert_eq!(text["author"], author);
            assert_eq!(mark["kind"], kind);
            assert_eq!(mark["author"], author);
            assert_ne!(mark["sourceId"], text["sourceId"]);
            let block = data["blocks"]
                .as_array()
                .expect("body blocks")
                .iter()
                .find(|block| &block["id"] == ref_id)
                .expect("physical paragraph is retained");
            let details = &block["details"];
            assert_eq!(
                details["officeWholeParagraphRevision"]["markSourceId"],
                mark["sourceId"]
            );
            assert_eq!(
                details["officeWholeParagraphRevision"]["textSourceId"],
                text["sourceId"]
            );
            let retained = details["sourceFormat"]["propertiesXml"]
                .as_str()
                .expect("clean paragraph properties");
            assert!(!retained.contains("<w:ins") && !retained.contains("<w:del"));
            if kind == "deletion" {
                assert_eq!(block["content"], "");
                assert!(details["officeWholeParagraphRevision"]["runs"][0]["sourceFormat"]["propertiesXml"].as_str().is_some_and(|xml| xml.contains("<w:b")));
            }
        }
    }

    #[test]
    fn inserted_paragraphs_preserve_nested_authors_and_empty_visible_content_in_docx() {
        for story in [false, true] {
            for empty in [false, true] {
                let visible = if empty { "" } else { "Ax🙂C" };
                let blocks = json!([
                    {"id": "added", "type": "paragraph", "runs": [{"text": visible}]},
                    {"id": "tail", "type": "paragraph", "runs": [{"text": "Tail"}]}
                ]);
                let mut changes = vec![json!({"id": "removed", "kind": "deletion",
                    "blockId": "added", "startOffset": if empty {0} else {4},
                    "endOffset": if empty {0} else {4}, "author": "Third",
                    "runs": [{"text": "Old", "bold": true}]})];
                if !empty {
                    changes.push(
                        json!({"id": "inserted", "kind": "insertion", "blockId": "added",
                        "startOffset": 1, "endOffset": 2, "author": "Second"}),
                    );
                }
                let mut model = json!({"kind": "document", "name": "nested-paragraph", "blocks": blocks,
                "metadata": {"documentRevisions": {"version": 1, "tracking": true,
                    "unresolved": [], "changes": changes, "paragraphs": [
                        {"id": "whole", "kind": "insertion", "blockId": "added", "author": "First"}
                    ]}}});
                if story {
                    model["sectionHeaderFooters"] = json!({"first": {
                        "header": format!("{visible}\nTail"), "storyContent": {"header": {
                            "runs": [], "paragraphs": [], "blocks": model["blocks"]
                        }}
                    }});
                    model["blocks"] =
                        json!([{"id": "body", "type": "paragraph", "runs": [{"text": "Body"}]}]);
                }
                let (bytes, _) = office_writer::export_docx_bytes(&model.to_string())
                    .expect("whole insertion permits independent child text revisions");
                let parsed = super::super::parse_office_bytes(&bytes, "nested-paragraph.docx")
                    .expect("native nested revisions reopen through the production reader");
                let envelope = serde_json::to_value(parsed).expect("parser DTO");
                let data = &envelope["payload"]["data"];
                let records = data["documentRevisions"]["revisions"]
                    .as_array()
                    .expect("separate native revision owners");
                assert_eq!(
                    records.len(),
                    if empty { 3 } else { 4 },
                    "a mark, outer content and independent children"
                );
                let outer = records
                    .iter()
                    .find(|change| change["scope"] == "text" && change["author"] == "First")
                    .expect("outer insertion survives even when all its visible text was deleted");
                assert_eq!(outer["text"], visible);
                let deleted = records
                    .iter()
                    .find(|change| change["author"] == "Third")
                    .expect("child deletion");
                assert_eq!(deleted["text"], "Old");
                assert_eq!(deleted["sourceRefs"][0]["start"], if empty { 0 } else { 4 });
                assert_eq!(
                    deleted["sourceRefs"][0]["end"],
                    deleted["sourceRefs"][0]["start"]
                );
                assert_eq!(
                    deleted["sourceRefs"][0]["story"],
                    if story { "header" } else { "body" }
                );
                if !story {
                    let proof = &data["blocks"][0]["details"]["officeWholeParagraphRevision"];
                    assert_eq!(proof["textSourceId"], outer["sourceId"]);
                    let children = proof["nested"]
                        .as_array()
                        .expect("verified direct child provenance");
                    assert_eq!(children.len(), if empty { 1 } else { 2 });
                    let removed = children
                        .iter()
                        .find(|child| child["kind"] == "deletion")
                        .expect("removed runs");
                    assert!(
                        removed["runs"][0]["sourceFormat"]["propertiesXml"]
                            .as_str()
                            .is_some_and(|xml| xml.contains("<w:b")),
                        "deleted run formatting remains available for rejection"
                    );
                }
            }
        }
    }

    #[test]
    fn archived_paragraph_children_roundtrip_with_independent_authors_and_text() {
        let emoji = '\u{1f642}';
        for story in ["body", "header", "footer"] {
            for empty in [false, true] {
                let visible = if empty {
                    String::new()
                } else {
                    format!("A{emoji}xC")
                };
                let position = if empty { 0 } else { 3 };
                let mut children = vec![json!({
                    "id": "child-del", "kind": "deletion", "blockId": "retired",
                    "startOffset": position, "endOffset": position, "author": "Second",
                    "sourceAuthorId": "source&2", "runs": [{"text": "Old", "bold": true}]
                })];
                if !empty {
                    children.push(json!({
                        "id": "child-ins", "kind": "insertion", "blockId": "retired",
                        "startOffset": 3, "endOffset": 4, "author": "Third", "sourceAuthorId": "source-3"
                    }));
                }
                let block =
                    json!({"id": "retired", "type": "paragraph", "runs": [{"text": visible}]});
                let mut model = json!({"kind": "document", "name": "archived-paragraph", "blocks": [
                    {"id": "tail", "type": "paragraph", "runs": [{"text": "Tail"}]}
                ], "metadata": {"documentRevisions": {"version": 1, "tracking": true, "unresolved": [],
                    "changes": [], "paragraphs": [{"id": "whole", "kind": "deletion", "author": "First",
                        "sourceAuthorId": "source-1", "beforeBlockId": "tail", "block": block, "children": children}]
                }}});
                if story != "body" {
                    let content = json!({"runs": [], "paragraphs": [], "blocks": model["blocks"]});
                    model["sectionHeaderFooters"] = json!({"first": {"storyContent": {}}});
                    model["sectionHeaderFooters"]["first"][story] = json!("Tail");
                    model["sectionHeaderFooters"]["first"]["storyContent"][story] = content;
                    model["blocks"] =
                        json!([{"id": "body", "type": "paragraph", "runs": [{"text": "Body"}]}]);
                }
                let (bytes, _) = office_writer::export_docx_bytes(&model.to_string())
                    .expect("archived children have a real native writer owner");
                let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).expect("DOCX ZIP");
                let mut xml = String::new();
                let part = if story == "body" {
                    "word/document.xml".to_owned()
                } else {
                    // Header/footer part numbering is package-local. Resolve the
                    // first section's default story through its actual OPC r:id.
                    let mut main = String::new();
                    archive
                        .by_name("word/document.xml")
                        .expect("main part")
                        .read_to_string(&mut main)
                        .expect("main XML");
                    let main = conditional_format_xml::parse(&main).expect("main XML tree");
                    let body = main
                        .children
                        .iter()
                        .find(|node| node.is(WORD, "body"))
                        .expect("body");
                    let section = body
                        .children
                        .iter()
                        .find(|node| node.is(WORD, "sectPr"))
                        .expect("section");
                    let reference = section
                        .children
                        .iter()
                        .find(|node| {
                            node.is(WORD, &format!("{story}Reference"))
                                && node.attribute_ns(WORD, "type") == Some("default")
                        })
                        .expect("default story reference");
                    let id = reference
                        .attribute_ns(
                            "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
                            "id",
                        )
                        .expect("story relationship id");
                    let mut rels = String::new();
                    archive
                        .by_name("word/_rels/document.xml.rels")
                        .expect("document relationships")
                        .read_to_string(&mut rels)
                        .expect("relationship XML");
                    let rels = conditional_format_xml::parse(&rels).expect("relationship tree");
                    let target = rels
                        .children
                        .iter()
                        .find(|node| node.attribute_ns("", "Id") == Some(id))
                        .and_then(|node| node.attribute_ns("", "Target"))
                        .expect("native story target");
                    if target.starts_with('/') {
                        target.trim_start_matches('/').to_owned()
                    } else {
                        format!("word/{target}")
                    }
                };
                archive
                    .by_name(&part)
                    .expect("native owner part")
                    .read_to_string(&mut xml)
                    .expect("native paragraph XML");
                assert!(
                    xml.contains("oouserid=\"source&amp;2\""),
                    "source author ID is escaped"
                );
                assert!(
                    xml.contains("<w:delText xml:space=\"preserve\">Old</w:delText>"),
                    "earlier deletion keeps delText"
                );
                if !empty {
                    assert!(
                        xml.contains("<w:t xml:space=\"preserve\">x</w:t>"),
                        "independent insertion keeps its own w:t"
                    );
                    assert!(
                        xml.contains(&format!(
                            "<w:delText xml:space=\"preserve\">A{emoji}</w:delText>"
                        )),
                        "direct parent text is serialized as deleted"
                    );
                }
                let parsed = super::super::parse_office_bytes(&bytes, "archived-paragraph.docx")
                    .expect("native child revisions reopen");
                let envelope = serde_json::to_value(parsed).expect("parser DTO");
                let data = &envelope["payload"]["data"];
                let records = data["documentRevisions"]["revisions"]
                    .as_array()
                    .expect("native changes");
                assert_eq!(records.len(), if empty { 3 } else { 4 });
                for revision in records {
                    assert_eq!(revision["sourceRefs"][0]["story"], story);
                    assert_eq!(revision["sourceRefs"][0]["start"], 0);
                    assert_eq!(revision["sourceRefs"][0]["end"], 0);
                }
                let outer = records
                    .iter()
                    .find(|revision| revision["scope"] == "text" && revision["author"] == "First")
                    .expect("outer deletion quote");
                let quote = if empty {
                    "Old".to_owned()
                } else {
                    format!("A{emoji}OldxC")
                };
                assert_eq!(
                    outer["text"], quote,
                    "Duke quotes every hidden run in native order"
                );
                if story == "body" {
                    let proof = &data["blocks"][0]["details"]["officeWholeParagraphRevision"];
                    assert_eq!(proof["sourceAuthorId"], "source-1");
                    assert_eq!(proof["nested"][0]["start"], position);
                    assert_eq!(proof["nested"][0]["sourceAuthorId"], "source&2");
                }

                // The same child model is active again after the parent is rejected.
                if story == "body" {
                    let mut reopened = model.clone();
                    let state = &mut reopened["metadata"]["documentRevisions"];
                    state["paragraphs"] = json!([]);
                    state["changes"] = json!(children);
                    reopened["blocks"]
                        .as_array_mut()
                        .expect("body blocks")
                        .insert(0, block);
                    let (bytes, _) = office_writer::export_docx_bytes(&reopened.to_string())
                        .expect("live child changes write after a parent rejection");
                    let parsed =
                        super::super::parse_office_bytes(&bytes, "restored-paragraph.docx")
                            .expect("live child changes reopen");
                    let envelope = serde_json::to_value(parsed).expect("parser DTO");
                    let boundaries = envelope["payload"]["data"]["documentRevisions"]["boundaries"]
                        .as_array()
                        .expect("native inline authors retain their source provenance");
                    let deleted = boundaries
                        .iter()
                        .find(|value| value["sourceAuthorId"] == "source&2")
                        .expect("independent input identity");
                    assert_eq!(deleted["startOffset"], position);
                    assert_eq!(deleted["endOffset"], position);
                }
            }
        }
    }

    #[test]
    fn only_the_direct_word_setting_enables_tracking() {
        let settings = |body: &str| {
            format!(
                "<o:settings xmlns:o=\"{STRICT_WORD}\" xmlns:e=\"urn:other\">{body}</o:settings>"
            )
        };
        assert!(tracking_setting(&settings("<o:trackRevisions/>")).expect("strict Word settings"));
        assert!(
            !tracking_setting(&settings("<o:trackRevisions o:val=\"0\"/>"))
                .expect("disabled tracking")
        );
        assert!(
            !tracking_setting(&settings("<e:trackRevisions/>")).expect("extension is independent")
        );
        assert!(tracking_setting(&settings("<o:trackRevisions/><o:trackRevisions/>")).is_err());
    }

    #[test]
    fn paragraph_format_revision_roundtrips_current_and_previous_properties_in_body_and_header() {
        for story in [false, true] {
            let blocks = json!([{ "id": "p", "type": "paragraph", "level": 0,
                "style": { "align": "right", "keepNext": true }, "runs": [{ "text": "Current 🙂" }] }]);
            let mut model = json!({ "kind": "document", "name": "paragraph-format", "blocks": blocks,
                "metadata": { "documentRevisions": { "version": 1, "tracking": true, "changes": [], "unresolved": [],
                    "paragraphFormats": [{ "id": "format", "kind": "formatting", "blockId": "p", "author": "Mira", "sourceAuthorId": "source&id", "date": "2026-12-06T00:00:00Z",
                        "before": { "type": "paragraph", "level": 0, "style": { "align": "center", "keepNext": false }, "metadata": {},
                            "sourceFormat": { "version": 1, "propertiesXml": "<w:pPr><w:kinsoku w:val=\"0\"/></w:pPr>",
                                "namespaces": { "w": WORD } } } }] } } });
            if story {
                model["sectionHeaderFooters"] = json!({ "first": { "header": "Current 🙂", "storyContent": { "header": {
                    "blocks": model["blocks"], "runs": [], "paragraphs": [] } } } });
                model["blocks"] =
                    json!([{ "id": "body", "type": "paragraph", "runs": [{ "text": "Body" }] }]);
            }
            let (bytes, _) = office_writer::export_docx_bytes(&model.to_string())
                .expect("native paragraph properties");
            let parsed = super::super::parse_office_bytes(&bytes, "paragraph-format.docx")
                .expect("production parser");
            let envelope = serde_json::to_value(parsed).expect("parser DTO");
            let data = &envelope["payload"]["data"];
            let revisions = data["documentRevisions"]["revisions"]
                .as_array()
                .expect("native records");
            assert_eq!(revisions.len(), 1, "one pPrChange record");
            assert_eq!(revisions[0]["scope"], "paragraph");
            assert_eq!(revisions[0]["kind"], "formatting");
            assert_eq!(revisions[0]["author"], "Mira");
            assert_eq!(
                revisions[0]["sourceRefs"][0]["story"],
                if story { "header" } else { "body" }
            );
            if !story {
                let proof = &data["blocks"][0]["details"]["officeParagraphFormatRevision"];
                assert_eq!(
                    proof["properties"], revisions[0]["properties"],
                    "promotion requires exact independent proof"
                );
                assert_eq!(proof["previous"]["details"]["style"]["align"], "center");
                assert_eq!(proof["previous"]["details"]["style"]["keepNext"], false);
                assert_eq!(proof["sourceAuthorId"], "source&id");
                assert!(
                    proof["previous"]["details"]["sourceFormat"]["propertiesXml"]
                        .as_str()
                        .expect("prior XML")
                        .contains("kinsoku"),
                    "unknown source properties survive the snapshot writer"
                );
            }
        }
    }
}
