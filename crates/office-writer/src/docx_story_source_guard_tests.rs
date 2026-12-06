// Drafts for the final unified verification stage; not executed in this phase.
use std::io::{Cursor, Read};

use serde_json::{Value, json};

use super::validate;

const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

#[test]
fn paragraph_format_source_proof_requires_old_and_current_properties_and_author() {
    let mut value = content(
        "<w:p><w:pPr><w:jc w:val=\"right\"/><w:pPrChange w:id=\"4\" w:author=\"Mira\" oouserid=\"source&amp;id\"><w:pPr><w:jc w:val=\"left\"/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>",
    );
    let reference = json!({ "nodeId": "docx:sample/word/header1.xml/story/0", "partName": "word/header1.xml", "story": "header", "offsetEncoding": "utf-16", "start": 0, "end": 4 });
    value["blocks"] = json!([{ "id": "p", "type": "paragraph", "runs": [{ "text": "Text" }], "metadata": { "sourceRefs": [reference] } }]);
    value["metadata"]["officeStoryRevisionSource"] = json!({ "version": 1, "partName": "word/header1.xml", "revisions": [{ "blockId": "p", "revision": {
        "scope": "paragraph", "kind": "formatting", "sourceId": "4", "author": "Mira", "sourceAuthorId": "source&id", "sourceRefs": [reference],
        "properties": { "before": [{ "name": "w:jc", "attributes": { "w:val": "left" }, "children": [] }],
            "after": [{ "name": "w:jc", "attributes": { "w:val": "right" }, "children": [] }] } } }] });
    assert!(
        validate(&value, "hdr").is_ok(),
        "a matched pPrChange may be replaced by the live revision model"
    );
    let source = value.clone();
    for key in ["author", "sourceId", "sourceAuthorId", "properties"] {
        value = source.clone();
        value["metadata"]["officeStoryRevisionSource"]["revisions"][0]["revision"][key] =
            json!("forged");
        assert!(
            validate(&value, "hdr").is_err(),
            "changed {key} cannot authorize source removal"
        );
    }
}

fn content(body: &str) -> Value {
    json!({ "blocks": [], "runs": [], "paragraphs": [], "metadata": {
        "officeStoryBlockSource": { "version": 1, "partName": "word/header1.xml" },
        "officeSource": { "version": 1, "xml": format!("<w:hdr xmlns:w=\"{WORD}\">{body}</w:hdr>"), "unsupportedFeatures": [] }
    } })
}

#[test]
fn native_tables_and_general_fields_use_block_adapters_despite_legacy_feature_flags() {
    let mut value = content(
        "<w:tbl><w:tblPr/><w:tr><w:tc><w:p><w:fldSimple w:instr=\"DOCVARIABLE stamp\"><w:r><w:t>8</w:t></w:r></w:fldSimple></w:p></w:tc></w:tr></w:tbl>",
    );
    value["metadata"]["officeSource"]["unsupportedFeatures"] =
        json!(["tables", "unknownFields", "nestedFieldCodes"]);
    assert!(validate(&value, "hdr").is_ok());
    value["metadata"]
        .as_object_mut()
        .unwrap()
        .remove("officeStoryBlockSource");
    assert!(
        validate(&value, "hdr")
            .unwrap_err()
            .message
            .contains("nativeBlockMapping")
    );
}

#[test]
fn unknown_sdt_properties_and_unmapped_drawings_cannot_disappear_in_tree_export() {
    for (body, feature) in [
        (
            "<w:p><w:sdt><w:sdtPr><w:id w:val=\"1\"/><w:date/></w:sdtPr><w:sdtContent><w:r><w:t>Date</w:t></w:r></w:sdtContent></w:sdt></w:p>",
            "contentControls",
        ),
        ("<w:p><w:r><w:drawing/></w:r></w:p>", "drawing"),
        (
            "<w:customXml><w:p><w:r><w:t>Bound</w:t></w:r></w:p></w:customXml>",
            "customXml",
        ),
    ] {
        let value = content(body);
        let before = value.clone();
        assert!(
            validate(&value, "hdr")
                .unwrap_err()
                .message
                .contains(feature)
        );
        assert_eq!(value, before, "rejection must keep the source capsule");
    }
}

#[test]
fn insertions_and_property_revisions_are_detected_even_when_flat_reader_did_not_flag_them() {
    for body in [
        "<w:p><w:ins w:id=\"2\"><w:r><w:t>Inserted</w:t></w:r></w:ins></w:p>",
        "<w:p><w:pPr><w:pPrChange w:id=\"2\"><w:pPr><w:keepNext/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>",
    ] {
        assert!(
            validate(&content(body), "hdr")
                .unwrap_err()
                .message
                .contains("trackedChanges")
        );
    }
}

#[test]
fn a_mapped_story_lock_is_allowed_but_a_missing_lock_is_rejected() {
    let mut value = content(
        "<w:p><w:sdt><w:sdtPr><w:id w:val=\"7\"/><w:tag w:val=\"office_story_lock_v1_7461696c\"/><w:lock w:val=\"contentLocked\"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Tail</w:t></w:r></w:sdtContent></w:sdt></w:p>",
    );
    value["locks"] =
        json!([{ "id": "tail", "startOffset": 0, "endOffset": 4, "lock": "contentLocked" }]);
    assert!(validate(&value, "hdr").is_ok());
    value["locks"] = json!([]);
    assert!(
        validate(&value, "hdr")
            .unwrap_err()
            .message
            .contains("contentControls")
    );
}

#[test]
fn a_source_hyperlink_needs_a_resolved_supported_target() {
    let mut value = content(
        "<w:p xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><w:hyperlink r:id=\"rId1\"><w:r><w:t>Link</w:t></w:r></w:hyperlink></w:p>",
    );
    assert!(
        validate(&value, "hdr")
            .unwrap_err()
            .message
            .contains("unresolvedHyperlink")
    );
    value["metadata"]["officeSource"]["relationshipsXml"] = json!(
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"https://example.test/\" TargetMode=\"External\"/></Relationships>"
    );
    assert!(validate(&value, "hdr").is_ok());
}

fn model_with_header(content: Value) -> Value {
    json!({ "kind": "document", "name": "story-guard", "blocks": [{ "id": "body", "type": "paragraph", "runs": [{ "text": "Body" }] }],
        "sectionHeaderFooters": { "first": { "header": "", "storyContent": { "header": content } } } })
}

fn revision_header() -> Value {
    let mut value = content(
        "<w:p><w:r><w:t>A</w:t></w:r><w:ins w:id=\"2\" w:author=\"Rae\"><w:r><w:t>🙂</w:t></w:r></w:ins><w:del w:id=\"3\" w:author=\"Mira\"><w:r><w:delText>old</w:delText></w:r></w:del></w:p>",
    );
    let reference = json!({ "nodeId": "docx:sample/word/header1.xml/story/0", "partName": "word/header1.xml", "story": "header", "offsetEncoding": "utf-16" });
    value["blocks"] = json!([{ "id": "header-p", "type": "paragraph", "runs": [{ "text": "A🙂" }], "metadata": { "sourceRefs": [reference] } }]);
    let mut inserted = reference.clone();
    inserted["start"] = json!(1);
    inserted["end"] = json!(3);
    let mut deleted = reference;
    deleted["start"] = json!(3);
    deleted["end"] = json!(3);
    value["metadata"]["officeStoryRevisionSource"] = json!({ "version": 1, "partName": "word/header1.xml", "revisions": [
        { "blockId": "header-p", "revision": { "sourceId": "2", "kind": "insertion", "scope": "text", "author": "Rae", "text": "🙂", "sourceRefs": [inserted] } },
        { "blockId": "header-p", "revision": { "sourceId": "3", "kind": "deletion", "scope": "text", "author": "Mira", "text": "old", "sourceRefs": [deleted] } }
    ] });
    value["metadata"]["officeSource"]["unsupportedFeatures"] = json!(["trackedChanges"]);
    value
}

#[test]
fn imported_story_revision_evidence_checks_owner_author_kind_text_and_utf16_range() {
    let original = revision_header();
    assert!(
        validate(&original, "hdr").is_ok(),
        "mapped insertion and deletion can be replaced by the editable revision model"
    );
    for (key, mismatch) in [
        ("author", json!("Other")),
        ("kind", json!("deletion")),
        ("text", json!("wrong")),
        ("sourceId", json!("7")),
    ] {
        let mut value = original.clone();
        value["metadata"]["officeStoryRevisionSource"]["revisions"][0]["revision"][key] = mismatch;
        assert!(
            validate(&value, "hdr").is_err(),
            "a mismatched {key} must not authorize dropping native revision markup"
        );
    }
    for (key, mismatch) in [
        ("partName", json!("word/header2.xml")),
        ("nodeId", json!("docx:sample/word/header1.xml/story/1")),
        ("end", json!(2)),
    ] {
        let mut value = original.clone();
        value["metadata"]["officeStoryRevisionSource"]["revisions"][0]["revision"]["sourceRefs"]
            [0][key] = mismatch;
        assert!(
            validate(&value, "hdr").is_err(),
            "a mismatched {key} cannot consume a source wrapper"
        );
    }
    let mut partial = original;
    partial["metadata"]["officeStoryRevisionSource"]["revisions"]
        .as_array_mut()
        .expect("fixture proof list")
        .pop();
    assert!(
        validate(&partial, "hdr")
            .expect_err("the deletion has no proof")
            .message
            .contains("trackedChanges"),
        "partial mapping keeps the unrecognized revision guard"
    );
}

#[test]
fn native_story_export_uses_current_revision_decisions_even_when_visible_text_matches_baseline() {
    for pending in [true, false] {
        let mut header = revision_header();
        header["runs"] = json!([{ "text": "A🙂" }]);
        header["metadata"]["officeSource"]["baseline"] = json!({ "text": "A🙂", "runs": [{ "text": "A🙂" }], "paragraphs": [], "fields": [], "locks": [] });
        let mut model = model_with_header(header);
        model["sectionHeaderFooters"]["first"]["header"] = json!("A🙂");
        model["metadata"] = json!({ "documentRevisions": { "version": 1, "tracking": true, "unresolved": [], "changes": if pending { json!([
            { "id": "inserted", "kind": "insertion", "blockId": "header-p", "author": "Rae", "startOffset": 1, "endOffset": 3 },
            { "id": "deleted", "kind": "deletion", "blockId": "header-p", "author": "Mira", "startOffset": 3, "endOffset": 3, "runs": [{ "text": "old" }] }
        ]) } else { json!([]) } } });
        let (bytes, _) = crate::export_docx_bytes(&model.to_string())
            .expect("mapped native story revisions export through the real writer");
        let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).expect("writer ZIP");
        let mut xml = String::new();
        archive
            .by_name("word/header1.xml")
            .expect("header part")
            .read_to_string(&mut xml)
            .expect("header XML");
        assert_eq!(
            xml.contains("<w:ins"),
            pending,
            "accepting an insertion cannot resurrect its original source wrapper"
        );
        assert_eq!(
            xml.contains("<w:del"),
            pending,
            "accepting a deletion cannot resurrect its original source text"
        );
        assert_eq!(
            xml.contains("old"),
            pending,
            "deleted text exists only while its revision remains pending"
        );
        assert!(
            xml.contains("🙂"),
            "visible UTF-16 text survives both revision states"
        );
    }
}

#[test]
fn accepted_whole_story_deletions_keep_auditable_provenance_after_the_owner_is_removed() {
    let mut header = content(
        "<w:p><w:pPr><w:rPr><w:del w:id=\"7\" w:author=\"Rae\"/></w:rPr></w:pPr><w:del w:id=\"8\" w:author=\"Rae\"><w:r><w:delText>Retired</w:delText></w:r></w:del></w:p><w:p><w:r><w:t>End</w:t></w:r></w:p>",
    );
    header["blocks"] = json!([{ "id": "end", "type": "paragraph", "runs": [{ "text": "End" }] }]);
    let reference = json!({ "nodeId": "docx:sample/word/header1.xml/story/0", "partName": "word/header1.xml", "story": "header", "offsetEncoding": "utf-16", "start": 0, "end": 0 });
    header["metadata"]["officeStoryRevisionSource"] = json!({ "version": 1, "partName": "word/header1.xml", "revisions": [
        { "blockId": "removed", "ownerRefs": [reference], "revision": { "sourceId": "7", "kind": "deletion", "scope": "paragraph_mark", "author": "Rae", "sourceRefs": [reference] } },
        { "blockId": "removed", "ownerRefs": [reference], "revision": { "sourceId": "8", "kind": "deletion", "scope": "text", "author": "Rae", "text": "Retired", "sourceRefs": [reference] } }
    ] });
    let model = model_with_header(header.clone());
    let (bytes, _) = crate::export_docx_bytes(&model.to_string())
        .expect("accepted deletion no longer owns a live paragraph");
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).expect("writer ZIP");
    let mut xml = String::new();
    archive
        .by_name("word/header1.xml")
        .expect("header part")
        .read_to_string(&mut xml)
        .expect("header XML");
    assert!(
        xml.contains("End") && !xml.contains("Retired") && !xml.contains("<w:del"),
        "accepted whole deletion cannot reappear from source XML"
    );
    header["metadata"]["officeStoryRevisionSource"]["revisions"]
        .as_array_mut()
        .expect("proof list")
        .remove(0);
    assert!(
        validate(&header, "hdr")
            .expect_err("unproved paragraph mark")
            .message
            .contains("trackedChanges"),
        "a text proof cannot consume its separate paragraph mark"
    );
}

#[test]
fn nested_story_sources_require_independent_proofs_for_every_revision_owner() {
    for empty in [false, true] {
        let original = nested_revision_header(empty);
        assert!(
            validate(&original, "hdr").is_ok(),
            "a proved outer insertion can own independent child deletions"
        );
        for index in 0..3 {
            let mut changed = original.clone();
            changed["metadata"]["officeStoryRevisionSource"]["revisions"][index]["revision"]["author"] =
                json!("Wrong");
            assert!(
                validate(&changed, "hdr").is_err(),
                "mismatched author {index} cannot authorize source replacement"
            );
            let mut missing = original.clone();
            missing["metadata"]["officeStoryRevisionSource"]["revisions"]
                .as_array_mut()
                .expect("proof list")
                .remove(index);
            assert!(
                validate(&missing, "hdr").is_err(),
                "missing proof {index} leaves an unknown source owner"
            );
        }
    }
}

fn nested_revision_header(empty: bool) -> Value {
    let visible = if empty { "" } else { "A🙂" };
    let ordinary = if empty {
        ""
    } else {
        "<w:r><w:t>A🙂</w:t></w:r>"
    };
    let mut value = content(&format!(
        "<w:p><w:pPr><w:rPr><w:ins w:id=\"1\" w:author=\"First\"/></w:rPr></w:pPr><w:ins w:id=\"2\" w:author=\"First\">{ordinary}<w:del w:id=\"3\" w:author=\"Second\"><w:r><w:delText>Old</w:delText></w:r></w:del></w:ins></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>"
    ));
    let reference = json!({"nodeId": "docx:sample/word/header1.xml/story/0", "partName": "word/header1.xml", "story": "header", "offsetEncoding": "utf-16"});
    let length = visible.encode_utf16().count();
    let mut point = reference.clone();
    point["start"] = json!(length);
    point["end"] = json!(length);
    let mut span = point.clone();
    span["start"] = json!(0);
    value["blocks"] = json!([
        {"id": "added", "type": "paragraph", "runs": [{"text": visible}], "metadata": {"sourceRefs": [reference]}},
        {"id": "tail", "type": "paragraph", "runs": [{"text": "Tail"}]}
    ]);
    value["metadata"]["officeStoryRevisionSource"] = json!({"version": 1, "partName": "word/header1.xml", "revisions": [
        {"blockId": "added", "revision": {"sourceId": "1", "kind": "insertion", "scope": "paragraph_mark", "author": "First", "sourceRefs": [point]}},
        {"blockId": "added", "revision": {"sourceId": "2", "kind": "insertion", "scope": "text", "author": "First", "text": visible, "sourceRefs": [span]}},
        {"blockId": "added", "revision": {"sourceId": "3", "kind": "deletion", "scope": "text", "author": "Second", "text": "Old", "sourceRefs": [point]}}
    ]});
    value
}

#[test]
fn rewriting_a_deleted_story_paragraph_audits_every_archived_child() {
    let mut header = content(concat!(
        r#"<w:p><w:pPr><w:rPr><w:del w:id="1" w:author="First" oouserid="native-first"/></w:rPr></w:pPr>"#,
        r#"<w:del w:id="2" w:author="First" oouserid="native-first"><w:r><w:delText>A</w:delText></w:r>"#,
        r#"<w:del w:id="3" w:author="Second" oouserid="native&amp;2"><w:r><w:delText>Old</w:delText></w:r></w:del>"#,
        r#"<w:ins w:id="4" w:author="Third"><w:r><w:t>x</w:t></w:r></w:ins></w:del></w:p>"#,
        r#"<w:p><w:r><w:t>Tail</w:t></w:r></w:p>"#,
    ));
    let reference = json!({"nodeId": "docx:sample/word/header1.xml/story/0", "partName": "word/header1.xml",
        "story": "header", "offsetEncoding": "utf-16", "start": 0, "end": 0});
    let evidence = |id, kind, scope, author, source_author, quote| {
        json!({"blockId": "retired", "ownerRefs": [reference], "revision": {"sourceId": id, "kind": kind, "scope": scope,
            "author": author, "sourceAuthorId": source_author, "text": quote, "sourceRefs": [reference]}})
    };
    header["blocks"] = json!([{"id": "tail", "type": "paragraph", "runs": [{"text": "Tail"}]}]);
    header["metadata"]["officeStoryRevisionSource"] = json!({"version": 1, "partName": "word/header1.xml", "revisions": [
        evidence("1", "deletion", "paragraph_mark", "First", Some("native-first"), None),
        evidence("2", "deletion", "text", "First", Some("native-first"), Some("AOldx")),
        evidence("3", "deletion", "text", "Second", Some("native&2"), Some("Old")),
        evidence("4", "insertion", "text", "Third", None, Some("x")),
    ]});
    assert!(
        validate(&header, "hdr").is_ok(),
        "each child has an independent source proof"
    );
    for key in ["author", "sourceAuthorId", "text", "sourceRefs"] {
        let mut changed = header.clone();
        changed["metadata"]["officeStoryRevisionSource"]["revisions"][2]["revision"][key] =
            json!("forged");
        assert!(
            validate(&changed, "hdr").is_err(),
            "a forged {key} cannot replace original markup"
        );
    }
    let model = model_with_header(header);
    let (bytes, _) =
        crate::export_docx_bytes(&model.to_string()).expect("accepted paragraph may be rewritten");
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).expect("writer ZIP");
    let mut xml = String::new();
    archive
        .by_name("word/header1.xml")
        .expect("header")
        .read_to_string(&mut xml)
        .expect("header XML");
    assert!(
        !xml.contains("<w:del") && !xml.contains("<w:ins"),
        "accepted archive markup is absent"
    );
    assert!(
        xml.contains("Tail") && !xml.contains("Old"),
        "the actual successor is retained"
    );
}

#[test]
fn accepting_a_native_outer_story_insertion_retains_only_pending_child_markup() {
    for empty in [false, true] {
        for pending in [true, false] {
            let header = nested_revision_header(empty);
            let offset = if empty { 0 } else { 3 };
            let mut model = model_with_header(header);
            model["metadata"] = json!({"documentRevisions": {"version": 1, "tracking": true, "unresolved": [],
                "changes": if pending {json!([
                    {"id": "child", "kind": "deletion", "blockId": "added", "author": "Second", "startOffset": offset,
                        "endOffset": offset, "runs": [{"text": "Old"}]}
                ])} else {json!([])}
            }});
            let (bytes, _) = crate::export_docx_bytes(&model.to_string())
                .expect("accepted parent and independent children serialize");
            let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).expect("writer ZIP");
            let mut xml = String::new();
            archive
                .by_name("word/header1.xml")
                .expect("header")
                .read_to_string(&mut xml)
                .expect("header XML");
            assert!(
                !xml.contains("<w:ins"),
                "accepted paragraph and outer insertion do not resurrect"
            );
            assert_eq!(
                xml.contains("<w:del"),
                pending,
                "child revision retains its independent decision"
            );
            assert_eq!(
                xml.contains("Old"),
                pending,
                "accepted deleted text is no longer serialized"
            );
            assert!(xml.contains("Tail"), "the paragraph successor survives");
        }
    }
}

#[test]
fn story_row_revision_source_uses_the_table_path_and_cell_count() {
    let mut header = content(concat!(
        r#"<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Old</w:t></w:r></w:p></w:tc></w:tr>"#,
        r#"<w:tr><w:trPr><w:ins w:id="7" w:author="Mira" oouserid="native&amp;7"/></w:trPr>"#,
        r#"<w:tc><w:p><w:r><w:t>New</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
    ));
    let owner = json!({"nodeId":"docx:sample/word/header1.xml/story/0","partName":"word/header1.xml",
        "story":"header","offsetEncoding":"utf-16"});
    let mut row = owner.clone();
    row["nodeId"] = json!("docx:sample/word/header1.xml/story/0/row/1/cell/0");
    header["blocks"] = json!([{"id":"table","type":"table","runs":[],"metadata":{"sourceRefs":[owner],
        "table":{"rows":[{"id":"old","cells":[{"id":"old-cell","blocks":[{"id":"old-p","type":"paragraph","runs":[{"text":"Old"}]}]}]},
            {"id":"new","cells":[{"id":"new-cell","blocks":[{"id":"new-p","type":"paragraph","runs":[{"text":"New"}]}]}]}]}}}]);
    header["metadata"]["officeStoryRevisionSource"] = json!({"version":1,"partName":"word/header1.xml","revisions":[
        {"blockId":"table","sourceRow":1,"ownerRefs":[owner],"revision":{"kind":"insertion","scope":"table_row","sourceId":"7",
            "author":"Mira","sourceAuthorId":"native&7","sourceRefs":[row]}}
    ]});
    assert!(
        validate(&header, "hdr").is_ok(),
        "source row proof matches the table and its one cell"
    );
    let mut altered = header.clone();
    altered["metadata"]["officeStoryRevisionSource"]["revisions"][0]["sourceRow"] = json!(0);
    assert!(
        validate(&altered, "hdr").is_err(),
        "a neighboring source row cannot claim this marker"
    );
    let mut altered = header.clone();
    altered["metadata"]["officeStoryRevisionSource"]["revisions"][0]["revision"]["sourceAuthorId"] =
        json!("forged");
    assert!(
        validate(&altered, "hdr").is_err(),
        "a different author ID cannot claim this marker"
    );
}

#[test]
fn table_format_story_audit_requires_both_native_property_sets() {
    let mut header = content(concat!(
        r#"<w:tbl><w:tblPr><w:jc w:val="center"/><w:tblPrChange w:id="8" w:author="Mira" oouserid="native-8">"#,
        r#"<w:tblPr><w:jc w:val="right"/></w:tblPr></w:tblPrChange></w:tblPr>"#,
        r#"<w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
    ));
    let owner = json!({"nodeId":"docx:sample/word/header1.xml/story/0","partName":"word/header1.xml",
        "story":"header","offsetEncoding":"utf-16"});
    header["metadata"]["officeStoryRevisionSource"] = json!({"version":1,"partName":"word/header1.xml","revisions":[
        {"blockId":"table","ownerRefs":[owner],"revision":{"kind":"formatting","scope":"table","sourceId":"8",
            "author":"Mira","sourceAuthorId":"native-8","sourceRefs":[owner],"properties":{
                "before":[{"name":"w:jc","attributes":{"w:val":"right"},"children":[]}],
                "after":[{"name":"w:jc","attributes":{"w:val":"center"},"children":[]}]
            }}}
    ]});
    assert!(
        validate(&header, "hdr").is_ok(),
        "an exact native table revision may be regenerated"
    );
    header["metadata"]["officeStoryRevisionSource"]["revisions"][0]["revision"]["properties"]["before"]
        [0]["attributes"]["w:val"] = json!("left");
    assert!(
        validate(&header, "hdr").is_err(),
        "different prior properties cannot authorize source replacement"
    );
}

#[test]
fn real_docx_block_tree_export_rejects_opaque_source_instead_of_saving_a_successful_empty_header() {
    let model = model_with_header(content("<w:p><w:r><w:drawing/></w:r></w:p>"));
    let before = model.clone();
    assert!(
        crate::export_docx_bytes(&model.to_string())
            .unwrap_err()
            .message
            .contains("drawing")
    );
    assert_eq!(model, before);
}

#[test]
fn real_docx_tree_export_writes_the_current_table_field_and_empty_tree_does_not_restore_old_text() {
    let mut header = content(
        "<w:tbl><w:tr><w:tc><w:p><w:fldSimple w:instr=\"DOCVARIABLE stamp\"><w:r><w:t>Old</w:t></w:r></w:fldSimple></w:p></w:tc></w:tr></w:tbl>",
    );
    header["metadata"]["officeSource"]["unsupportedFeatures"] = json!(["tables", "unknownFields"]);
    header["blocks"] = json!([{ "id": "table", "type": "table", "runs": [], "metadata": { "table": { "rows": [{ "cells": [{ "blocks": [
        { "id": "header-p", "type": "paragraph", "runs": [{ "text": "New" }], "metadata": { "documentTextFields": { "version": 1, "fields": [
            { "id": "stamp", "field": "DOCVARIABLE", "instruction": "DOCVARIABLE stamp", "startOffset": 0, "endOffset": 3 }
        ] } } }
    ] }] }] } } }]);
    let mut model = model_with_header(header);
    for empty in [false, true] {
        if empty {
            model["sectionHeaderFooters"]["first"]["storyContent"]["header"]["blocks"] = json!([]);
        }
        let (bytes, _) = crate::export_docx_bytes(&model.to_string()).unwrap();
        let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
        let mut xml = String::new();
        zip.by_name("word/header1.xml")
            .unwrap()
            .read_to_string(&mut xml)
            .unwrap();
        assert!(!xml.contains("Old"));
        assert_eq!(
            !office_io_common::chart_xml::parse(&xml)
                .unwrap()
                .descendants("tbl")
                .is_empty(),
            !empty
        );
        assert_eq!(xml.contains("DOCVARIABLE stamp"), !empty);
        assert_eq!(xml.contains("New"), !empty);
    }
}

fn mapped_native_header(raw: &str, body: &str) -> Value {
    let mut header = content(&format!(
        "<w:sdt>{raw}<w:sdtContent>{body}</w:sdtContent></w:sdt>"
    ));
    header["blocks"] = json!([{"id":"header-p","type":"paragraph","runs":[{"text":"Current text"}],"style":{},"metadata":{}}]);
    let mut model = model_with_header(header);
    model["contentControls"] = json!([{"id":"mapped","type":"richText","placement":"block","blockId":"header-p","startOffset":0,"endOffset":12,
      "blockRange":{"blockIds":["header-p"]},"alias":"Native alias","tag":"author","lock":"sdtLocked","rawSdtPr":raw}]);
    model
}

#[test]
fn mapped_native_story_sdt_preserves_alias_locks_and_unknown_namespaced_properties() {
    let raw = format!(
        "<w:sdtPr xmlns:w=\"{WORD}\" xmlns:f=\"urn:future\"><w:id w:val=\"17\"/><w:alias w:val=\"Native alias\"/><w:tag w:val=\"author\"/><w:lock w:val=\"sdtLocked\"/><f:preserve f:hint=\"keep\"/></w:sdtPr>"
    );
    let model = mapped_native_header(&raw, "<w:p><w:r><w:t>Old text</w:t></w:r></w:p>");
    let (bytes, _) = crate::export_docx_bytes(&model.to_string()).unwrap();
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut xml = String::new();
    archive
        .by_name("word/header1.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    for text in [
        "Current text",
        "Native alias",
        "sdtLocked",
        "preserve",
        "hint=\"keep\"",
    ] {
        assert!(xml.contains(text));
    }
    assert!(!xml.contains("Old text"));
}

#[test]
fn a_mapped_control_in_another_story_cannot_prove_an_unmapped_source_wrapper() {
    let raw = format!("<w:sdtPr xmlns:w=\"{WORD}\"><w:id w:val=\"17\"/></w:sdtPr>");
    let mut model = mapped_native_header(&raw, "<w:p><w:r><w:t>Old</w:t></w:r></w:p>");
    model["contentControls"][0]["blockId"] = json!("body");
    model["contentControls"][0]["blockRange"] = json!({"blockIds":["body"]});
    model["contentControls"][0]["endOffset"] = json!(4);
    assert!(
        crate::export_docx_bytes(&model.to_string())
            .unwrap_err()
            .message
            .contains("contentControls")
    );
}

#[test]
fn stale_native_properties_and_duplicate_wrappers_cannot_reuse_a_single_sdt_proof() {
    let raw = format!(
        "<w:sdtPr xmlns:w=\"{WORD}\"><w:id w:val=\"17\"/><w:alias w:val=\"Native alias\"/></w:sdtPr>"
    );
    let mut model = mapped_native_header(&raw, "<w:p><w:r><w:t>Old</w:t></w:r></w:p>");
    model["contentControls"][0]["rawSdtPr"] = json!(raw.replace("Native alias", "Stale alias"));
    assert!(
        crate::export_docx_bytes(&model.to_string())
            .unwrap_err()
            .message
            .contains("contentControls")
    );
    let mut model = mapped_native_header(&raw, "<w:p><w:r><w:t>Old</w:t></w:r></w:p>");
    model["sectionHeaderFooters"]["first"]["storyContent"]["header"]["metadata"]["officeSource"]
        ["xml"] = json!(format!(
        "<w:hdr xmlns:w=\"{WORD}\"><w:sdt>{raw}<w:sdtContent><w:p/></w:sdtContent></w:sdt><w:sdt>{raw}<w:sdtContent><w:p/></w:sdtContent></w:sdt></w:hdr>"
    ));
    assert!(
        crate::export_docx_bytes(&model.to_string())
            .unwrap_err()
            .message
            .contains("contentControls")
    );
}

#[test]
fn a_proven_sdt_does_not_hide_unsupported_actual_content_or_wrapper_attributes() {
    let raw = format!("<w:sdtPr xmlns:w=\"{WORD}\"><w:id w:val=\"17\"/></w:sdtPr>");
    for (body, feature) in [
        ("<w:p><w:r><w:drawing/></w:r></w:p>", "drawing"),
        (
            "<w:p><w:ins><w:r><w:t>Added</w:t></w:r></w:ins></w:p>",
            "trackedChanges",
        ),
    ] {
        let model = mapped_native_header(&raw, body);
        assert!(
            crate::export_docx_bytes(&model.to_string())
                .unwrap_err()
                .message
                .contains(feature)
        );
    }
    let mut model = mapped_native_header(&raw, "<w:p/>");
    let xml=model["sectionHeaderFooters"]["first"]["storyContent"]["header"]["metadata"]["officeSource"]["xml"].as_str().unwrap().replace("<w:sdt>","<w:sdt w:custom=\"keep\">");
    model["sectionHeaderFooters"]["first"]["storyContent"]["header"]["metadata"]["officeSource"]
        ["xml"] = json!(xml);
    assert!(
        crate::export_docx_bytes(&model.to_string())
            .unwrap_err()
            .message
            .contains("contentControlWrapperAttributes")
    );
}
