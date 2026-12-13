//! Native note/revision roundtrips; no snapshot cache is used as proof.
use std::io::{Cursor, Read, Write};

use office_io_common::conditional_format_xml::{self, Element};
use serde_json::{Value, json};
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

fn source(kind: &str) -> Value {
    json!({ "version": 1, "sourceXml": format!("<w:{kind}Ref xmlns:w=\"{WORD}\"/>"),
        "sourceFormat": { "version": 1, "propertiesXml": "<w:rPr/>", "namespaces": { "w": WORD } } })
}

fn fixture() -> Value {
    let mut model = json!({ "kind": "document", "name": "paired-note-revisions", "blocks": [{
        "id": "body", "type": "paragraph", "runs": [
            { "id": "lead", "text": "Body " },
            { "id": "foot-ref", "text": "1", "metadata": { "note": { "type": "footnote", "noteId": "foot" } } },
            { "id": "middle", "text": " between " },
            { "id": "end-ref", "text": "i", "metadata": { "note": { "type": "endnote", "noteId": "end" } } }
        ] }], "metadata": { "documentRevisions": { "version": 1, "tracking": false, "unresolved": [], "changes": [] } } });
    for (kind, id, native_id) in [("footnote", "foot", 7), ("endnote", "end", 42)] {
        let block = format!("{id}-body");
        model[format!("{kind}s")] = json!({ (id): { "id": id, "referenceBlockId": "body", "referenceRunId": format!("{id}-ref"),
            "text": "Lead New", "showBodyReference": true,
            "content": { "blocks": [{ "id": block, "type": "paragraph", "runs": [{ "id": format!("{id}-text"), "text": "Lead New" }],
                "metadata": { "officeNoteBodyMarkers": { "version": 1, "kind": kind, "markers": [
                    { "id": format!("{id}-middle"), "offset": 5, "noteReferenceCount": 0, "source": source(kind) },
                    { "id": format!("{id}-end"), "offset": 8, "noteReferenceCount": 0, "source": source(kind) }
                ] } } }], "runs": [], "paragraphs": [] },
            "metadata": { "officeNoteSource": { "version": 1, "nativeId": native_id, "partName": format!("word/{kind}s.xml"),
                "noteType": "normal", "openingXml": format!("<w:{kind} xmlns:w=\"{WORD}\" w:id=\"{native_id}\"/>"),
                "bodyMarkerLayout": { "version": 1, "complete": true, "showBodyReference": true,
                    "occurrenceIds": [format!("{id}-middle"), format!("{id}-end")] } } } } });
        let changes = model["metadata"]["documentRevisions"]["changes"]
            .as_array_mut()
            .expect("draft changes");
        changes.push(json!({ "id": format!("{id}-old"), "kind": "deletion", "blockId": block, "startOffset": 5, "endOffset": 5,
            "author": "Mira", "runs": [{ "text": "Old" }] }));
        changes.push(json!({ "id": format!("{id}-new"), "kind": "insertion", "blockId": block, "startOffset": 5, "endOffset": 8, "author": "Mira" }));
    }
    model
}

fn part(bytes: &[u8], name: &str) -> String {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).expect("native DOCX ZIP");
    let mut xml = String::new();
    archive
        .by_name(name)
        .expect("native part")
        .read_to_string(&mut xml)
        .expect("native XML");
    xml
}

// Assert expanded XML names and attributes, not serializer prefix/attribute order.
fn has_word_element(xml: &str, name: &str, attributes: &[(&str, &str)]) -> bool {
    fn contains(node: &Element, name: &str, attributes: &[(&str, &str)]) -> bool {
        (node.is(WORD, name)
            && attributes
                .iter()
                .all(|(key, value)| node.attribute_ns(WORD, key) == Some(*value)))
            || node
                .children
                .iter()
                .any(|child| contains(child, name, attributes))
    }
    let root = conditional_format_xml::parse(xml).expect("valid namespace-aware native XML");
    contains(&root, name, attributes)
}

fn word_text(xml: &str) -> String {
    fn collect(node: &Element, output: &mut String) {
        // Custom body symbols are real w:t runs too, but are not note text.
        if node.is(WORD, "r")
            && node
                .attribute_ns("urn:office-studio:document-notes:1", "bodyMarker")
                .is_some()
        {
            return;
        }
        if node.is(WORD, "t") {
            output.push_str(&node.text);
        }
        for child in &node.children {
            collect(child, output);
        }
    }
    let root = conditional_format_xml::parse(xml).expect("valid native XML text");
    let mut output = String::new();
    collect(&root, &mut output);
    output
}

fn edited_part(bytes: &[u8], target: &str, from: &str, to: &str) -> Vec<u8> {
    let mut input = ZipArchive::new(Cursor::new(bytes)).expect("DOCX to modify externally");
    let mut output = ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..input.len() {
        let mut entry = input.by_index(index).expect("ZIP entry");
        let mut data = Vec::new();
        entry.read_to_end(&mut data).expect("ZIP bytes");
        let name = entry.name().expect("UTF-8 ZIP entry name");
        if name == target {
            let xml = String::from_utf8(data).expect("native XML");
            assert!(
                xml.contains(from),
                "external editor must change an existing native run"
            );
            data = xml.replace(from, to).into_bytes();
        }
        output
            .start_file(name, SimpleFileOptions::default())
            .expect("rewritten entry");
        output.write_all(&data).expect("rewritten bytes");
    }
    output.finish().expect("rewritten package").into_inner()
}

fn markers(value: &Value, found: &mut Vec<Value>) {
    match value {
        Value::Object(object) => {
            if let Some(collection) = object.get("noteBodyMarkers") {
                found.extend(
                    collection["markers"]
                        .as_array()
                        .expect("native marker collection")
                        .iter()
                        .cloned(),
                );
            }
            for child in object.values() {
                markers(child, found);
            }
        }
        Value::Array(array) => {
            for child in array {
                markers(child, found);
            }
        }
        _ => {}
    }
}

#[test]
fn positioned_note_markers_survive_native_page_and_column_break_paragraphs() {
    let mut model = fixture();
    model["metadata"]["documentRevisions"]["changes"] = json!([]);
    for (kind, id, block_kind) in [
        ("footnote", "foot", "pageBreak"),
        ("endnote", "end", "columnBreak"),
    ] {
        let break_id = format!("{id}-break");
        let marker_id = format!("{id}-number");
        let note = &mut model[format!("{kind}s")][id];
        note["metadata"]["officeNoteSource"]["bodyMarkerLayout"]["occurrenceIds"] =
            json!([marker_id]);
        note["content"]["blocks"] = json!([
            { "id": break_id, "type": block_kind, "runs": [], "metadata": {
                "officeNoteBodyMarkers": { "version": 1, "kind": kind, "markers": [
                    { "id": marker_id, "offset": 0, "noteReferenceCount": 0, "source": source(kind) }
                ] },
            } },
            { "id": format!("{id}-text"), "type": "paragraph", "runs": [{ "text": "Lead New" }] },
        ]);
    }
    let (bytes, _) = office_writer::export_docx_bytes(&model.to_string())
        .expect("writing an imported break paragraph must consume its number marker");
    let dto = crate::parser::parse_document_bytes(&bytes, "positioned-breaks.docx")
        .expect("the resulting note parts reopen");
    let dto = serde_json::to_value(dto).expect("the reopened parser payload serializes");
    for (kind, id, break_attribute, break_value) in [
        ("footnote", "foot", "pageBreak", "page"),
        ("endnote", "end", "columnBreak", "column"),
    ] {
        let xml = part(&bytes, &format!("word/{kind}s.xml"));
        let reference = format!("<w:{kind}Ref");
        let boundary = format!("<w:br w:type=\"{break_value}\"/>");
        let (start, tail) = xml
            .split_once(&reference)
            .expect("native number before boundary");
        assert!(
            !start.contains(&boundary),
            "the numbered note begins before the break"
        );
        assert!(
            tail.split_once("</w:p>")
                .is_some_and(|(value, _)| value.contains(&boundary)),
            "the number and physical break stay in the same native paragraph"
        );
        let break_block = dto["payload"]["data"]["blocks"]
            .as_array()
            .expect("native blocks")
            .iter()
            .find(|block| block["details"]["noteBodyMarkers"]["kind"] == kind)
            .expect("the opened break has a current marker collection");
        assert_eq!(break_block["details"][break_attribute], true);
        let mut reopened = Vec::new();
        markers(break_block, &mut reopened);
        assert_eq!(reopened.len(), 1);
        assert_eq!(reopened[0]["id"], format!("{id}-number"));
        assert_eq!(reopened[0]["sourceOffset"], 0);
    }
}

#[test]
fn note_revisions_keep_native_ids_interior_repeated_marks_and_authors_after_external_reopen() {
    let (bytes, _) = office_writer::export_docx_bytes(&fixture().to_string())
        .expect("notes with positioned markers");
    let body = part(&bytes, "word/document.xml");
    assert!(
        has_word_element(&body, "footnoteReference", &[("id", "7")]),
        "retain destination native footnote ID: {body}"
    );
    assert!(
        has_word_element(&body, "endnoteReference", &[("id", "42")]),
        "retain destination native endnote ID"
    );
    for (kind, id) in [("footnote", "foot"), ("endnote", "end")] {
        let name = format!("word/{kind}s.xml");
        let xml = part(&bytes, &name);
        let mark = format!("<w:{kind}Ref");
        assert_eq!(
            xml.matches(&mark).count(),
            2,
            "no extra marker may be generated at paragraph start"
        );
        assert!(
            xml.find("Lead ").expect("fixture retains the leading text")
                < xml
                    .find(&mark)
                    .expect("fixture retains the reference marker"),
            "first mark stays after ordinary note text"
        );
        assert!(
            xml.contains("<w:delText xml:space=\"preserve\">Old</w:delText>"),
            "deleted note text remains native revision markup"
        );
        let external = edited_part(&bytes, &name, ">New</w:t>", ">Edited</w:t>");
        let parsed = crate::parse_office_bytes(&external, "external-note.docx")
            .expect("native external note edit");
        let envelope = serde_json::to_value(parsed).expect("typed parser DTO");
        let data = &envelope["payload"]["data"];
        let revisions = data["documentRevisions"]["revisions"]
            .as_array()
            .expect("native note revisions");
        let edited = revisions
            .iter()
            .find(|revision| revision["text"] == "Edited")
            .expect("external edit cannot revive cached New text");
        let boundaries = data["documentRevisions"]["boundaries"]
            .as_array()
            .expect("verified native marker affinity");
        let boundary = boundaries
            .iter()
            .find(|boundary| boundary["id"] == edited["id"])
            .expect("insertion has native marker boundaries");
        assert_eq!(
            boundary["startBodyMarkerCount"], 1,
            "insertion begins after the first marker"
        );
        assert_eq!(
            boundary["endBodyMarkerCount"], 1,
            "insertion ends before the last marker"
        );
        assert_eq!(
            edited["author"], "Mira",
            "native author survives external text edit"
        );
        assert_eq!(
            edited["sourceRefs"][0]["partName"], name,
            "revision stays in its native note part"
        );
        let mut found = Vec::new();
        markers(data, &mut found);
        for (suffix, offset) in [("middle", 5), ("end", 11)] {
            let marker = found
                .iter()
                .find(|marker| marker["id"] == format!("{id}-{suffix}"))
                .expect("persistent body marker identity");
            assert_eq!(
                marker["sourceOffset"], offset,
                "marker follows actual externally edited native text"
            );
        }
    }
}

#[test]
fn deleted_text_can_remain_before_a_body_marker_at_the_same_display_offset() {
    let mut model = fixture();
    let changes = model["metadata"]["documentRevisions"]["changes"]
        .as_array_mut()
        .expect("changes");
    changes[0]["startBodyMarkerCount"] = json!(0);
    changes[0]["endBodyMarkerCount"] = json!(0);
    let (bytes, _) =
        office_writer::export_docx_bytes(&model.to_string()).expect("deletion before decoration");
    let xml = part(&bytes, "word/footnotes.xml");
    assert!(
        xml.find("</w:del>").expect("deleted text")
            < xml.find("<w:footnoteRef").expect("body marker"),
        "independent decoration must follow this deletion"
    );
    let parsed = crate::parse_office_bytes(&bytes, "before-marker.docx").expect("native reparse");
    let envelope = serde_json::to_value(parsed).expect("DTO");
    let data = &envelope["payload"]["data"]["documentRevisions"];
    let deletion = data["revisions"]
        .as_array()
        .expect("revisions")
        .iter()
        .find(|revision| {
            revision["text"] == "Old"
                && revision["sourceRefs"][0]["partName"] == "word/footnotes.xml"
        })
        .expect("native deletion");
    let boundary = data["boundaries"]
        .as_array()
        .expect("boundaries")
        .iter()
        .find(|boundary| boundary["id"] == deletion["id"])
        .expect("native deletion affinity");
    assert_eq!(
        boundary["startBodyMarkerCount"], 0,
        "native XML proves the marker is after this deletion"
    );
}

#[test]
fn malformed_or_missing_body_marker_geometry_cannot_silently_relocate_to_the_first_paragraph() {
    for invalid in [json!(99), json!(-1), json!(1.5)] {
        let mut model = fixture();
        model["footnotes"]["foot"]["content"]["blocks"][0]["metadata"]["officeNoteBodyMarkers"]["markers"]
            [0]["offset"] = invalid;
        assert!(
            office_writer::export_docx_bytes(&model.to_string()).is_err(),
            "reject invalid source geometry instead of moving a mark"
        );
    }
    let mut model = fixture();
    model["footnotes"]["foot"]["content"]["blocks"][0]["metadata"]
        .as_object_mut()
        .expect("metadata")
        .remove("officeNoteBodyMarkers");
    assert!(
        office_writer::export_docx_bytes(&model.to_string()).is_err(),
        "complete native occurrence evidence requires a current collection"
    );
}

#[test]
fn an_inserted_note_writes_its_reference_as_native_revision_and_keeps_the_whole_note_part() {
    let mut model = fixture();
    model["metadata"]["documentRevisions"]["notes"] = json!([
        { "id": "insert-foot", "kind": "insertion", "noteKind": "footnote", "noteId": "foot", "blockId": "body",
            "referenceRunId": "foot-ref", "author": "Nora", "date": "2026-12-05T12:00:00Z" },
        { "id": "insert-end", "kind": "insertion", "noteKind": "endnote", "noteId": "end", "blockId": "body",
            "referenceRunId": "end-ref", "author": "Nora", "date": "2026-12-05T12:00:00Z" }
    ]);
    let (bytes, _) =
        office_writer::export_docx_bytes(&model.to_string()).expect("native note insertions");
    let body = part(&bytes, "word/document.xml");
    for kind in ["footnote", "endnote"] {
        let marker = body
            .find(&format!("<w:{kind}Reference"))
            .expect("real reference");
        let before = &body[..marker];
        let start = before.rfind("<w:ins ").expect("native insertion wrapper");
        assert!(
            !body[start..marker].contains("</w:ins>"),
            "the insertion owns the reference atom"
        );
        assert!(
            body[start..marker].contains("w:author=\"Nora\""),
            "the note insertion has its own author"
        );
        assert!(
            part(&bytes, &format!("word/{kind}s.xml")).contains("Lead "),
            "owned note contents remain in the native part"
        );
    }
    let parsed = crate::parse_office_bytes(&bytes, "inserted-notes.docx")
        .expect("native note insertion reparse");
    let envelope = serde_json::to_value(parsed).expect("typed DTO");
    let revisions = envelope["payload"]["data"]["documentRevisions"]["revisions"]
        .as_array()
        .expect("native revisions");
    let insertions = revisions
        .iter()
        .filter(|change| change["kind"] == "insertion" && change["author"] == "Nora")
        .collect::<Vec<_>>();
    assert_eq!(
        insertions.len(),
        2,
        "both independent note references retain their native revisions"
    );
    for change in insertions {
        assert_eq!(
            change["sourceRefs"][0]["partName"], "word/document.xml",
            "revision remains at its real reference owner"
        );
        assert_eq!(
            change["childEnd"]
                .as_u64()
                .expect("native revision has an end child boundary")
                - change["childStart"]
                    .as_u64()
                    .expect("native revision has a start child boundary"),
            1,
            "the source witness counts exactly one note token"
        );
    }
}

#[test]
fn inserted_note_revision_cannot_be_written_against_a_reused_run_or_other_note() {
    for (run, note, block) in [
        ("missing", "foot", "body"),
        ("foot-ref", "end", "body"),
        ("foot-ref", "foot", "other"),
    ] {
        let mut model = fixture();
        model["metadata"]["documentRevisions"]["notes"] = json!([
            { "id": "note-insertion", "kind": "insertion", "noteKind": "footnote", "noteId": note,
                "blockId": block, "referenceRunId": run, "author": "Nora" }
        ]);
        assert!(
            office_writer::export_docx_bytes(&model.to_string()).is_err(),
            "invalid insertion ownership must not disappear on save"
        );
    }
}

#[test]
fn moved_body_symbols_adopt_the_destination_note_kind_without_changing_source_provenance() {
    for (from_kind, from_id, to_kind, to_id) in [
        ("footnote", "foot", "endnote", "end"),
        ("endnote", "end", "footnote", "foot"),
    ] {
        let mut model = fixture();
        model["metadata"]["documentRevisions"]["changes"] = json!([]);
        let mut moved = model[format!("{from_kind}s")][from_id]["content"]["blocks"][0]["metadata"]
            ["officeNoteBodyMarkers"]["markers"]
            .as_array_mut()
            .expect("source note body markers")
            .remove(0);
        moved["source"]["sourceFormat"]["propertiesXml"] = json!("<w:rPr><w:b/></w:rPr>");
        let provenance = moved["source"].clone();
        moved["id"] = json!("moved-symbol");
        moved["offset"] = json!(8);
        model[format!("{to_kind}s")][to_id]["content"]["blocks"][0]["metadata"]
            ["officeNoteBodyMarkers"]["markers"]
            .as_array_mut()
            .expect("destination note body markers")
            .push(moved);
        model["metadata"]["documentRevisions"]["bodyMarkers"] = json!([
            { "id": "removed-symbol", "kind": "deletion", "noteKind": from_kind, "noteId": from_id,
              "markerId": format!("{from_id}-middle"), "author": "Symbol mover",
              "anchor": { "blockId": format!("{from_id}-body"), "offset": 5,
                          "noteReferenceCount": 0, "bodyMarkerCount": 0 }, "source": provenance },
            { "id": "inserted-symbol", "kind": "insertion", "noteKind": to_kind, "noteId": to_id,
              "markerId": "moved-symbol", "author": "Symbol mover", "blockId": format!("{to_id}-body") }
        ]);
        let (bytes, _) = office_writer::export_docx_bytes(&model.to_string())
            .expect("cross-kind symbols export through their actual hosts");
        let original = part(&bytes, &format!("word/{from_kind}s.xml"));
        let destination = part(&bytes, &format!("word/{to_kind}s.xml"));
        assert!(
            original.contains("<w:del "),
            "the source symbol stays rejectable"
        );
        let inserted = destination.find("<w:ins ").expect("destination insertion");
        let end = destination[inserted..]
            .find("</w:ins>")
            .expect("insertion end")
            + inserted;
        let fragment = &destination[inserted..end];
        assert!(
            fragment.contains(&format!("<w:{to_kind}Ref"))
                && !fragment.contains(&format!("<w:{from_kind}Ref")),
            "native symbol follows the destination kind while the source note remains unchanged"
        );
        assert!(
            has_word_element(
                &format!("<w:root xmlns:w=\"{WORD}\">{fragment}</w:ins></w:root>"),
                "b",
                &[]
            ),
            "the moved symbol keeps its source text formatting: {fragment}"
        );
        let parsed = crate::parse_office_bytes(&bytes, "cross-kind-symbol.docx")
            .expect("cross-kind note symbols parse from native parts");
        let envelope = serde_json::to_value(parsed).expect("typed parser DTO");
        let data = &envelope["payload"]["data"];
        let mut found = Vec::new();
        markers(data, &mut found);
        let marker = found
            .iter()
            .find(|marker| marker["id"] == "moved-symbol")
            .expect("native destination retains the moved symbol identity");
        assert_eq!(
            marker["sourceOffset"], 8,
            "the native marker remains at its authored boundary"
        );
        let revisions = data["documentRevisions"]["revisions"]
            .as_array()
            .expect("native symbol revisions");
        assert!(
            revisions.iter().any(|change| change["kind"] == "insertion"
                && change["author"] == "Symbol mover"
                && change["sourceRefs"][0]["story"] == to_kind),
            "destination review belongs to the target note kind"
        );
        assert_eq!(
            model[format!("{to_kind}s")][to_id]["content"]["blocks"][0]["metadata"]["officeNoteBodyMarkers"]
                ["markers"][2]["source"]["sourceXml"],
            source(from_kind)["sourceXml"],
            "writing never rewrites retained native provenance in place"
        );
    }
}

#[test]
fn independent_body_symbol_insertions_and_deletions_keep_native_wrappers_and_boundary_proofs() {
    let mut model = fixture();
    model["metadata"]["documentRevisions"]["changes"] = json!([]);
    model["footnotes"]["foot"]["content"]["blocks"][0]["metadata"]["officeNoteBodyMarkers"]["markers"]
        .as_array_mut().expect("fixture symbols").remove(0);
    model["metadata"]["documentRevisions"]["bodyMarkers"] = json!([
        { "id": "removed-symbol", "kind": "deletion", "noteKind": "footnote", "noteId": "foot", "markerId": "foot-middle",
            "author": "Symbol author", "anchor": { "blockId": "foot-body", "offset": 5, "noteReferenceCount": 0, "bodyMarkerCount": 0 }, "source": source("footnote") },
        { "id": "inserted-symbol", "kind": "insertion", "noteKind": "endnote", "noteId": "end", "markerId": "end-middle",
            "author": "Symbol author", "blockId": "end-body" }
    ]);
    let (bytes, _) =
        office_writer::export_docx_bytes(&model.to_string()).expect("independent symbol revisions");
    for (kind, tag) in [("footnote", "del"), ("endnote", "ins")] {
        let xml = part(&bytes, &format!("word/{kind}s.xml"));
        let start = xml
            .find(&format!("<w:{tag} "))
            .expect("native symbol wrapper");
        let end = xml[start..]
            .find(&format!("</w:{tag}>"))
            .expect("closed native wrapper")
            + start;
        assert!(
            xml[start..end].contains(&format!("<w:{kind}Ref")),
            "wrapper owns the symbol itself"
        );
        assert!(
            !xml[start..end].contains("Lead "),
            "wrapper must not claim adjacent authored text"
        );
    }
    let parsed = crate::parse_office_bytes(&bytes, "symbols.docx").expect("native symbol parse");
    let envelope = serde_json::to_value(parsed).expect("typed DTO");
    let boundaries = envelope["payload"]["data"]["documentRevisions"]["boundaries"]
        .as_array()
        .expect("verified boundaries");
    assert!(
        boundaries
            .iter()
            .any(|boundary| boundary["deletedBodyMarker"]["source"]["version"] == 1),
        "removed symbol retains recoverable native source"
    );
    assert!(
        boundaries
            .iter()
            .any(|boundary| boundary["startBodyMarkerCount"] == 0
                && boundary["endBodyMarkerCount"] == 1),
        "inserted symbol advances the independent symbol rank"
    );
}

#[test]
fn deleted_note_wrappers_keep_pure_references_and_their_real_native_bodies() {
    let mut model = fixture();
    let state = &mut model["metadata"]["documentRevisions"];
    state["changes"] = json!([]);
    model["endnotes"]["end"]["customMark"] = json!("※");
    let mut removals = Vec::new();
    for (kind, id, offset) in [("footnote", "foot", 5), ("endnote", "end", 14)] {
        let collection = format!("{kind}s");
        let mut note = model[&collection][id].take();
        model[&collection]
            .as_object_mut()
            .expect("note map")
            .remove(id);
        note["text"] = json!(format!("Removed {kind} content"));
        note["content"]["blocks"][0]["runs"][0]["text"] = note["text"].clone();
        let reference = model["blocks"][0]["runs"]
            .as_array_mut()
            .expect("body runs")
            .remove(if kind == "footnote" { 1 } else { 2 });
        removals.push(json!({
            "id": format!("{id}-removed"), "kind": "deletion", "noteKind": kind, "noteId": id,
            "author": "Reviewer", "reference": reference,
            "anchor": { "blockId": "body", "offset": offset, "noteReferenceCount": 0, "bodyMarkerCount": 0 },
            "archive": { "notes": [{ "kind": kind, "note": note }] }
        }));
    }
    model["metadata"]["documentRevisions"]["noteDeletions"] = json!(removals);
    let (bytes, _) =
        office_writer::export_docx_bytes(&model.to_string()).expect("tracked note removal export");
    let main = part(&bytes, "word/document.xml");
    assert_eq!(
        main.matches("<w:del ").count(),
        2,
        "one real wrapper per deleted reference"
    );
    assert!(
        has_word_element(&main, "footnoteReference", &[("id", "7")]),
        "footnote retains native ID"
    );
    assert!(
        has_word_element(
            &main,
            "endnoteReference",
            &[("id", "42"), ("customMarkFollows", "1")]
        ),
        "custom endnote retains native ID and custom mark"
    );
    assert!(
        main.contains("<w:delText xml:space=\"preserve\">※</w:delText>"),
        "custom mark is inside the removed reference"
    );
    for kind in ["footnote", "endnote"] {
        let note = part(&bytes, &format!("word/{kind}s.xml"));
        assert!(
            word_text(&note).contains(&format!("Removed {kind} content")),
            "native note part retains the archived body: {note}"
        );
    }
    let parsed =
        crate::parse_office_bytes(&bytes, "deleted-notes.docx").expect("native deletion parse");
    let envelope = serde_json::to_value(parsed).expect("typed payload");
    let payload = &envelope["payload"]["data"];
    let boundaries = payload["documentRevisions"]["boundaries"]
        .as_array()
        .expect("proved deletion wrappers");
    for (kind, id, mark) in [("footnote", 7, ""), ("endnote", 42, "※")] {
        assert!(
            boundaries.iter().any(|boundary| {
                let source = &boundary["deletedNoteReference"];
                source["noteReference"]["kind"] == kind
                    && source["noteReference"]["id"] == id
                    && source["text"] == mark
            }),
            "matching native deletion proof for {kind}"
        );
    }
}

fn movement_fixture() -> Value {
    let mut model = fixture();
    let reference = model["blocks"][0]["runs"]
        .as_array_mut()
        .expect("body reference runs")
        .remove(1);
    model["metadata"]["documentRevisions"]["changes"] = json!([]);
    model["sectionHeaderFooters"] = json!({ "first": {
        "header": "Header 1", "linkToPrevious": false,
        "storyContent": { "header": { "runs": [], "paragraphs": [], "blocks": [{
            "id": "header", "type": "paragraph", "runs": [
                { "id": "header-lead", "text": "Header " }, reference
            ]
        }] } }
    } });
    model["footnotes"]["foot"]["referenceBlockId"] = json!("header");
    model["metadata"]["documentRevisions"]["noteMoves"] = json!([{
        "id": "move-foot", "noteKind": "footnote", "noteId": "foot", "author": "Mira",
        "reference": model["sectionHeaderFooters"]["first"]["storyContent"]["header"]["blocks"][0]["runs"][1],
        "from": { "blockId": "body", "offset": 5, "noteReferenceCount": 0, "bodyMarkerCount": 0 },
        "blockId": "header", "referenceRunId": "foot-ref"
    }]);
    model
}

fn deleted_movement_target_fixture() -> Value {
    let mut model = movement_fixture();
    let reference =
        model["sectionHeaderFooters"]["first"]["storyContent"]["header"]["blocks"][0]["runs"]
            .as_array_mut()
            .expect("header references")
            .remove(1);
    let note = model["footnotes"]
        .as_object_mut()
        .expect("footnote collection")
        .remove("foot")
        .expect("moved note definition");
    let moves = model["metadata"]["documentRevisions"]["noteMoves"].take();
    model["metadata"]["documentRevisions"]["noteMoves"] = json!([]);
    model["metadata"]["documentRevisions"]["noteDeletions"] = json!([{
        "id": "deleted-moved-foot", "kind": "deletion", "noteKind": "footnote", "noteId": "foot",
        "reference": reference, "author": "Reviewer", "host": { "kind": "story", "sectionId": "first", "story": "header" },
        "anchor": { "blockId": "header", "offset": 7, "noteReferenceCount": 0, "bodyMarkerCount": 0 },
        "archive": { "notes": [{ "kind": "footnote", "note": note }], "revisions": { "noteMoves": moves } }
    }]);
    model
}

#[test]
fn a_live_move_keeps_its_native_origin_inside_a_deleted_source_note() {
    let mut model = movement_fixture();
    model["metadata"]["documentRevisions"]["noteMoves"][0]["from"] = json!({
        "blockId": "owner-source", "offset": 2, "noteReferenceCount": 0, "bodyMarkerCount": 0
    });
    model["metadata"]["documentRevisions"]["noteMoves"][0]["host"] = json!({
        "kind": "note", "noteKind": "footnote", "noteId": "owner"
    });
    model["metadata"]["documentRevisions"]["noteDeletions"] = json!([{
        "id": "deleted-owner", "kind": "deletion", "noteKind": "footnote", "noteId": "owner", "author": "Reviewer",
        "reference": { "id": "owner-ref", "text": "A", "metadata": { "note": { "type": "footnote", "noteId": "owner" } } },
        "anchor": { "blockId": "body", "offset": 5, "noteReferenceCount": 0, "bodyMarkerCount": 0 },
        "archive": { "notes": [{ "kind": "footnote", "note": {
            "id": "owner", "text": "abcd", "customMark": "A", "referenceBlockId": "body", "referenceRunId": "owner-ref",
            "content": { "runs": [], "paragraphs": [], "blocks": [{ "id": "owner-source", "type": "paragraph", "runs": [{ "id": "owner-text", "text": "abcd" }] }] }
        } }] }
    }]);
    let (bytes, _) =
        office_writer::export_docx_bytes(&model.to_string()).expect("source archive move export");
    let notes = part(&bytes, "word/footnotes.xml");
    assert!(
        notes.contains("<w:moveFrom "),
        "the removed source body retains the original native move range"
    );
    assert!(
        has_word_element(&notes, "footnoteReference", &[("id", "7")]),
        "the original range keeps the target note's identity"
    );
    let parsed = crate::parse_office_bytes(&bytes, "archived-source-move.docx")
        .expect("source archive native parse");
    let payload = serde_json::to_value(parsed).expect("typed source archive DTO");
    let revisions = payload["payload"]["data"]["documentRevisions"]["revisions"]
        .as_array()
        .expect("native source ranges");
    let origin = revisions
        .iter()
        .find(|revision| revision["kind"] == "move_from")
        .expect("retained source move");
    assert_eq!(
        origin["sourceRefs"][0]["story"], "footnote",
        "the original range is kept in its archived note story"
    );
}

#[test]
fn a_deleted_move_target_consumes_its_paired_range_and_has_parent_deletion_evidence() {
    let (bytes, _) =
        office_writer::export_docx_bytes(&deleted_movement_target_fixture().to_string())
            .expect("deleted move destination export");
    let header = part(&bytes, "word/header1.xml");
    let removed = header.find("<w:del ").expect("target deletion wrapper");
    let moved = header
        .find("<w:moveTo ")
        .expect("retained destination move wrapper");
    let end = header.find("</w:del>").expect("target deletion end");
    assert!(
        removed < moved && moved < end,
        "the target move remains inside its real deletion"
    );
    let parsed = crate::parse_office_bytes(&bytes, "deleted-move-target.docx")
        .expect("nested reference revision parse");
    let payload = serde_json::to_value(parsed).expect("typed retained destination DTO");
    let data = &payload["payload"]["data"]["documentRevisions"];
    let revisions = data["revisions"].as_array().expect("retained revisions");
    let deletion = revisions
        .iter()
        .find(|revision| revision["kind"] == "deletion")
        .expect("native reference deletion");
    let target = revisions
        .iter()
        .find(|revision| revision["kind"] == "move_to")
        .expect("retained native move destination");
    let boundaries = data["boundaries"]
        .as_array()
        .expect("retained reference evidence");
    let proof = boundaries
        .iter()
        .find(|boundary| boundary["id"] == target["id"])
        .expect("nested target evidence");
    assert_eq!(
        proof["parentDeletionSourceId"], deletion["sourceId"],
        "a retained move has an explicit parent deletion"
    );
    assert_eq!(
        proof["retainedNoteReference"]["noteReference"]["id"], 7,
        "retained target identity is native, not generated label text"
    );
    assert_eq!(
        proof["startOffset"], proof["endOffset"],
        "a deleted target does not occupy final document text"
    );
}

#[test]
fn a_pending_note_insertion_inside_deletion_remains_reviewable_after_native_reopen() {
    let mut model = deleted_movement_target_fixture();
    let archive =
        &mut model["metadata"]["documentRevisions"]["noteDeletions"][0]["archive"]["revisions"];
    archive["noteMoves"] = json!([]);
    archive["notes"] = json!([{
        "id": "move-foot", "kind": "insertion", "noteKind": "footnote", "noteId": "foot", "author": "Mira",
        "blockId": "header", "referenceRunId": "foot-ref"
    }]);
    let (bytes, _) = office_writer::export_docx_bytes(&model.to_string())
        .expect("retained note insertion export");
    let header = part(&bytes, "word/header1.xml");
    assert!(
        header.contains("<w:ins "),
        "the surviving insertion remains inside its deletion archive"
    );
    let parsed = crate::parse_office_bytes(&bytes, "retained-note-insertion.docx")
        .expect("retained insertion parse");
    let payload = serde_json::to_value(parsed).expect("typed retained insertion DTO");
    let data = &payload["payload"]["data"]["documentRevisions"];
    let insertion = data["revisions"]
        .as_array()
        .expect("native insertion revisions")
        .iter()
        .find(|revision| revision["kind"] == "insertion")
        .expect("retained native insertion");
    let proof = data["boundaries"]
        .as_array()
        .expect("retained insertion evidence")
        .iter()
        .find(|boundary| boundary["id"] == insertion["id"])
        .expect("proved nested insertion");
    assert_eq!(
        proof["retainedNoteReference"]["noteReference"]["id"], 7,
        "nested insertion retains the real reference definition"
    );
    assert!(
        proof["parentDeletionSourceId"].is_string(),
        "nested insertion retains its owning deletion"
    );
}

#[test]
fn a_retained_move_destination_cannot_claim_another_paragraph() {
    let mut model = deleted_movement_target_fixture();
    model["metadata"]["documentRevisions"]["noteDeletions"][0]["archive"]["revisions"]["noteMoves"]
        [0]["blockId"] = json!("body");
    assert!(
        office_writer::export_docx_bytes(&model.to_string()).is_err(),
        "archived references enforce the same destination ownership as live references"
    );
}

#[test]
fn moved_note_ranges_keep_both_native_story_owners_and_one_note_identity_after_external_reopen() {
    let (bytes, _) = office_writer::export_docx_bytes(&movement_fixture().to_string())
        .expect("paired note movement across native stories");
    let main = part(&bytes, "word/document.xml");
    let header = part(&bytes, "word/header1.xml");
    assert!(
        main.contains("<w:moveFrom "),
        "original reference has a native moveFrom wrapper"
    );
    assert!(
        header.contains("<w:moveTo "),
        "destination reference has a native moveTo wrapper"
    );
    assert!(
        has_word_element(&main, "footnoteReference", &[("id", "7")]),
        "source retains the native note identity: {main}"
    );
    assert!(
        has_word_element(&header, "footnoteReference", &[("id", "7")]),
        "destination retains the same native note identity"
    );
    let external = edited_part(
        &bytes,
        "word/header1.xml",
        ">Header </w:t>",
        ">Edited header </w:t>",
    );
    let parsed = crate::parse_office_bytes(&external, "external-note-movement.docx")
        .expect("reopen native paired reference ranges after an external edit");
    let envelope = serde_json::to_value(parsed).expect("typed movement DTO");
    let revisions = envelope["payload"]["data"]["documentRevisions"]["revisions"]
        .as_array()
        .expect("native movement revisions");
    let origin = revisions
        .iter()
        .find(|revision| revision["kind"] == "move_from")
        .expect("original native move range");
    let destination = revisions
        .iter()
        .find(|revision| revision["kind"] == "move_to")
        .expect("destination native move range");
    assert_eq!(
        origin["moveName"], destination["moveName"],
        "shared name pairs ranges independently of their source part"
    );
    assert_eq!(
        origin["sourceRefs"][0]["partName"], "word/document.xml",
        "original boundary retains its native story"
    );
    assert_eq!(
        destination["sourceRefs"][0]["partName"], "word/header1.xml",
        "destination boundary retains its native story"
    );
    let boundaries = envelope["payload"]["data"]["documentRevisions"]["boundaries"]
        .as_array()
        .expect("native reference movement evidence");
    for revision in [origin, destination] {
        let boundary = boundaries
            .iter()
            .find(|boundary| boundary["id"] == revision["id"])
            .expect("move wrapper has a verified reference boundary");
        assert_eq!(
            boundary["movedNoteReference"]["noteReference"]["id"], 7,
            "neither side is replaced by deleted or inserted label text"
        );
    }
}

#[test]
fn a_missing_destination_cannot_be_exported_as_a_successful_note_move() {
    let mut model = movement_fixture();
    model["metadata"]["documentRevisions"]["noteMoves"][0]["referenceRunId"] =
        json!("missing-reference");
    assert!(
        office_writer::export_docx_bytes(&model.to_string()).is_err(),
        "both sides must be consumed even when their source parts differ"
    );
}

#[test]
fn a_rebased_move_origin_uses_the_surviving_paragraph_after_source_deletion_and_external_typing() {
    let mut model = movement_fixture();
    model["blocks"] = json!([{ "id": "survivor", "type": "paragraph", "runs": [
        { "id": "survivor-text", "text": "🙂Survivor" },
        { "id": "end-ref", "text": "i", "metadata": { "note": { "type": "endnote", "noteId": "end" } } }
    ] }]);
    model["endnotes"]["end"]["referenceBlockId"] = json!("survivor");
    model["metadata"]["documentRevisions"]["noteMoves"][0]["from"] = json!({ "blockId": "survivor", "offset": 2, "noteReferenceCount": 0, "bodyMarkerCount": 0 });
    let (bytes, _) = office_writer::export_docx_bytes(&model.to_string())
        .expect("write the rebased movement on its actual surviving paragraph");
    let main = part(&bytes, "word/document.xml");
    assert!(
        main.find(">🙂</w:t>").expect("surviving prefix")
            < main.find("<w:moveFrom ").expect("rebased native origin"),
        "native origin remains after a complete UTF-16 prefix"
    );
    let external = edited_part(&bytes, "word/document.xml", ">🙂</w:t>", ">🙂Later </w:t>");
    let parsed = crate::parse_office_bytes(&external, "deleted-source-movement.docx")
        .expect("native movement reopens independently of the removed source paragraph");
    let envelope = serde_json::to_value(parsed).expect("typed movement DTO");
    let state = &envelope["payload"]["data"]["documentRevisions"];
    let revisions = state["revisions"].as_array().expect("native moves");
    let origin = revisions
        .iter()
        .find(|revision| revision["kind"] == "move_from")
        .expect("rebased original reference");
    let destination = revisions
        .iter()
        .find(|revision| revision["kind"] == "move_to")
        .expect("actual destination reference");
    assert_eq!(
        origin["moveName"], destination["moveName"],
        "paragraph deletion does not split the shared native movement group"
    );
    let boundary = state["boundaries"]
        .as_array()
        .expect("native move proofs")
        .iter()
        .find(|boundary| boundary["id"] == origin["id"])
        .expect("surviving origin proof");
    assert_eq!(
        boundary["startOffset"], 8,
        "external prefix text rebases the exact UTF-16 origin"
    );
    assert_eq!(
        boundary["movedNoteReference"]["noteReference"]["id"], 7,
        "the moved reference retains its existing note body and native ID"
    );
}

#[test]
fn a_deleted_symbol_on_a_surviving_note_paragraph_reopens_before_its_retained_tied_symbol() {
    let mut model = fixture();
    model["metadata"]["documentRevisions"]["changes"] = json!([]);
    model["footnotes"]["foot"]["text"] = json!("🙂Survivor");
    model["footnotes"]["foot"]["content"]["blocks"] = json!([{
        "id": "foot-survivor", "type": "paragraph", "runs": [{ "id": "foot-text", "text": "🙂Survivor" }],
        "metadata": { "officeNoteBodyMarkers": { "version": 1, "kind": "footnote", "markers": [
            { "id": "foot-end", "offset": 0, "noteReferenceCount": 0, "source": source("footnote") }
        ] } }
    }]);
    model["metadata"]["documentRevisions"]["bodyMarkers"] = json!([{
        "id": "deleted-source-symbol", "kind": "deletion", "noteKind": "footnote", "noteId": "foot", "markerId": "foot-middle",
        "author": "Mira", "anchor": { "blockId": "foot-survivor", "offset": 0, "noteReferenceCount": 0, "bodyMarkerCount": 0 },
        "source": source("footnote")
    }]);
    let (bytes, _) = office_writer::export_docx_bytes(&model.to_string())
        .expect("a deleted source symbol writes at the surviving native paragraph");
    let xml = part(&bytes, "word/footnotes.xml");
    let deletion_end = xml.find("</w:del>").expect("deleted symbol wrapper");
    assert!(
        xml[deletion_end..].contains("<w:footnoteRef"),
        "the retained tied symbol follows the deletion event"
    );
    let parsed = crate::parse_office_bytes(&bytes, "deleted-source-symbol.docx")
        .expect("native note symbol reopens without an original paragraph");
    let envelope = serde_json::to_value(parsed).expect("typed native symbol DTO");
    let boundary = envelope["payload"]["data"]["documentRevisions"]["boundaries"]
        .as_array()
        .expect("native symbol proofs")
        .iter()
        .find(|boundary| !boundary["deletedBodyMarker"].is_null())
        .expect("deleted source symbol proof");
    assert_eq!(boundary["startOffset"], 0, "surviving paragraph boundary");
    assert_eq!(
        boundary["startBodyMarkerCount"], 0,
        "rejection restores the old symbol before its retained tied neighbor"
    );
}

#[test]
fn reopened_settings_keep_native_selector_attributes_after_a_numbering_edit() {
    let mut model = fixture();
    for kind in ["footnote", "endnote"] {
        let xml = format!(r#"<w:{kind}Pr xmlns:w="{WORD}" xmlns:ext="urn:note-selector"><w:{kind} w:id="-1" ext:owner="{kind}-divider"/><w:{kind} w:id="0" ext:owner="{kind}-continuation"/></w:{kind}Pr>"#);
        model["noteSettings"][kind] = json!({"startNumber": 4, "metadata": {"officeNoteProperties": {
            "version": 1, "kind": kind, "xml": xml, "baseline": {}
        }}});
    }
    let (bytes, _) = office_writer::export_docx_bytes(&model.to_string()).expect("edit numbering");
    let settings = part(&bytes, "word/settings.xml");
    let dto = crate::parser::parse_document_bytes(&bytes, "selectors.docx").expect("reopen notes");
    let data = serde_json::to_value(dto).expect("native payload");
    for kind in ["footnote", "endnote"] {
        let reopened = &data["payload"]["data"]["noteSettings"][kind];
        assert_eq!(reopened["startNumber"], 4);
        let source = reopened["metadata"]["officeNoteProperties"]["xml"].as_str().expect("source properties");
        for suffix in ["divider", "continuation"] {
            let owner = format!("{kind}-{suffix}");
            assert!(settings.contains(&owner) && source.contains(&owner));
        }
    }
}

#[test]
fn image_only_notes_reopen_with_a_real_native_marker_and_local_media_relationship() {
    const PNG: &str = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==";
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let mut model = fixture();
    model["metadata"]["documentRevisions"]["changes"] = json!([]);
    for (kind, id) in [("footnote", "foot"), ("endnote", "end")] {
        let note = &mut model[format!("{kind}s")][id];
        note.as_object_mut().expect("note").remove("metadata");
        note["text"] = json!("");
        note["content"]["blocks"] = json!([{
            "id": format!("{id}-picture"), "type": "image", "runs": [], "metadata": {"image": {
                "src": format!("data:image/png;base64,{PNG}"), "width": 40, "height": 30,
                "wrappingStyle": "inline", "alt": format!("{id}-illustration")
            }}
        }]);
    }
    let (bytes, _) = office_writer::export_docx_bytes(&model.to_string()).expect("write note pictures");
    let opened = crate::parser::parse_document_bytes(&bytes, "note-pictures.docx").expect("reopen both notes");
    let dto = serde_json::to_value(opened).expect("parser document");
    let blocks = dto["payload"]["data"]["blocks"].as_array().expect("story blocks");
    for kind in ["footnote", "endnote"] {
        let xml = part(&bytes, &format!("word/{kind}s.xml"));
        let story = conditional_format_xml::parse(&xml).expect("story XML");
        let paragraphs: Vec<_> = story.descendants("p").into_iter()
            .filter(|p| !p.descendants("pic").is_empty()).collect();
        assert_eq!(paragraphs.len(), 1);
        assert_eq!(paragraphs[0].descendants(&format!("{kind}Ref")).len(), 1);
        let blips = paragraphs[0].descendants("blip");
        assert_eq!(blips.len(), 1);
        let embed = blips[0].attribute_ns(REL, "embed").expect("embedded media");
        let rels = part(&bytes, &format!("word/_rels/{kind}s.xml.rels"));
        let relationships = conditional_format_xml::parse(&rels).expect("note relationships");
        assert!(relationships.children.iter().any(|rel| {
            rel.attribute_ns("", "Id") == Some(embed)
                && rel.attribute_ns("", "Type").is_some_and(|value| value.ends_with("/image"))
                && rel.attribute_ns("", "Target").is_some_and(|value| value.contains("media/"))
        }));
        let block = blocks.iter().find(|block| block["details"]["noteBodyMarkers"]["kind"] == kind)
            .expect("native picture paragraph retains its body marker");
        let mut found = Vec::new();
        markers(block, &mut found);
        assert_eq!(found.len(), 1);
        assert_eq!(found[0]["sourceOffset"], 0);
    }
}

#[test]
fn implicit_reference_precedes_a_leading_structural_block_and_is_not_moved_to_later_text() {
    for first in ["divider", "pageBreak", "columnBreak"] {
        let mut model = fixture();
        model["metadata"]["documentRevisions"]["changes"] = json!([]);
        for (kind, id) in [("footnote", "foot"), ("endnote", "end")] {
            let note = &mut model[format!("{kind}s")][id];
            note.as_object_mut().unwrap().remove("metadata");
            note["text"] = json!("Later text");
            note["showBodyReference"] = json!(true);
            note["content"]["blocks"] = json!([
                {"id":format!("{id}-first"),"type":first,"runs":[]},
                {"id":format!("{id}-next"),"type":"paragraph","runs":[{"id":format!("{id}-run"),"text":"Later text"}]}
            ]);
        }
        let (bytes, _) = office_writer::export_docx_bytes(&model.to_string()).expect("write structural notes");
        let dto = crate::parser::parse_document_bytes(&bytes, "structural-notes.docx").expect("open structural notes");
        let data = serde_json::to_value(dto).unwrap();
        let blocks = data["payload"]["data"]["blocks"].as_array().unwrap();
        for kind in ["footnote", "endnote"] {
            let xml = part(&bytes, &format!("word/{kind}s.xml"));
            let story = conditional_format_xml::parse(&xml).unwrap();
            let marker = format!("{kind}Ref");
            let note = story.descendants(kind).into_iter()
                .find(|note| note.descendants("t").iter().any(|text| text.text == "Later text"))
                .expect("the authored note, not a separator story");
            let paragraphs = note.descendants("p");
            assert_eq!(paragraphs.len(), 2);
            assert_eq!(story.descendants(&marker).len(), 1);
            assert_eq!(paragraphs[0].descendants(&marker).len(), 1);
            // An empty divider can have a generated input run (<w:t></w:t>).
            // The marker must precede all actual text, in the same paragraph as the break.
            assert!(paragraphs[0].descendants("t").iter().all(|text| text.text.is_empty()));
            assert!(paragraphs[1].descendants(&marker).is_empty());
            assert!(paragraphs[1].descendants("t").iter().any(|text| text.text == "Later text"));
            let breaks = paragraphs[0].descendants("br");
            if first == "divider" {
                assert!(breaks.is_empty());
            } else {
                assert_eq!(breaks.len(), 1);
                let expected = if first == "pageBreak" { "page" } else { "column" };
                assert_eq!(breaks[0].attribute_ns(WORD, "type"), Some(expected));
            }
            let found = blocks.iter().find(|block| block["details"]["noteBodyMarkers"]["kind"] == kind).unwrap();
            assert_eq!(found["details"]["noteBodyMarkers"]["markers"][0]["sourceOffset"], 0);
        }
    }
}

#[test]
fn columns_in_notes_keep_the_native_reference_before_the_layout_table() {
    let mut model = fixture();
    model["metadata"]["documentRevisions"]["changes"] = json!([]);
    for (kind, id) in [("footnote", "foot"), ("endnote", "end")] {
        let note = &mut model[format!("{kind}s")][id];
        note.as_object_mut().unwrap().remove("metadata");
        note["showBodyReference"] = json!(true);
        note["text"] = json!("Left\nRight");
        let column = |side: &str| json!({
            "id": format!("{id}-{side}"), "widthRatio": 1,
            "blocks": [{"id": format!("{id}-{side}-p"), "type": "paragraph", "level": 0,
                "runs": [{"id": format!("{id}-{side}-r"), "text": side}], "style": {}, "metadata": {}}]
        });
        note["content"]["blocks"] = json!([{
            "id": format!("{id}-columns"), "type": "columns", "level": 0, "runs": [], "style": {}, "metadata": {},
            "columns": {"version": 1, "gap": 20, "horizontalPadding": 8, "minHeight": 81,
                "layout": "fixed", "responsive": "shrink", "columns": [column("Left"), column("Right")]}
        }]);
    }
    let (bytes, _) = office_writer::export_docx_bytes(&model.to_string()).expect("write note columns");
    let opened = crate::parser::parse_document_bytes(&bytes, "note-columns.docx").expect("open note columns");
    let dto = serde_json::to_value(opened).unwrap();
    let blocks = dto["payload"]["data"]["blocks"].as_array().unwrap();
    for kind in ["footnote", "endnote"] {
        let xml = part(&bytes, &format!("word/{kind}s.xml"));
        let story = conditional_format_xml::parse(&xml).unwrap();
        let note = story.descendants(kind).into_iter()
            .find(|node| !node.descendants("tbl").is_empty()).expect("note with layout table");
        let marker = format!("{kind}Ref");
        assert_eq!(note.descendants(&marker).len(), 1);
        let prefix = &note.descendants("p")[0];
        assert_eq!(prefix.descendants(&marker).len(), 1);
        assert!(prefix.descendants("t").is_empty());
        let table = &note.descendants("tbl")[0];
        assert!(table.descendants(&marker).is_empty());
        assert_eq!(table.descendants("tc").len(), 2);
        for side in ["Left", "Right"] {
            assert!(table.descendants("t").iter().any(|text| text.text == side));
        }
        let owner = blocks.iter().find(|block| block["details"]["noteBodyMarkers"]["kind"] == kind)
            .expect("reopened prefix marker");
        assert_eq!(owner["details"]["noteBodyMarkers"]["markers"][0]["sourceOffset"], 0);
    }
}

#[test]
fn tied_structural_markers_stay_in_the_current_picture_or_divider_paragraph() {
    const PNG: &str = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==";
    for variant in ["image", "divider"] {
        let mut model = fixture();
        model["metadata"]["documentRevisions"]["changes"] = json!([]);
        for (kind, id) in [("footnote", "foot"), ("endnote", "end")] {
            let note = &mut model[format!("{kind}s")][id];
            let mut structural = note["content"]["blocks"][0].clone();
            structural["type"] = json!(variant);
            structural["runs"] = json!([]);
            let markers = &mut structural["metadata"]["officeNoteBodyMarkers"]["markers"];
            for marker in markers.as_array_mut().unwrap() {
                marker["offset"] = json!(0);
            }
            if variant == "image" {
                structural["metadata"]["image"] = json!({"src": format!("data:image/png;base64,{PNG}"),
                    "width": 32, "height": 24, "alt": "Marked illustration", "wrappingStyle": "inline"});
            }
            note["text"] = json!("Before");
            note["content"]["blocks"] = json!([
                {"id":format!("{id}-before"),"type":"paragraph","runs":[{"text":"Before"}]}, structural
            ]);
        }
        let (bytes, _) = office_writer::export_docx_bytes(&model.to_string()).expect("write structural markers");
        let parsed = crate::parser::parse_document_bytes(&bytes, "marked-picture.docx").expect("open structural markers");
        let dto = serde_json::to_value(parsed).unwrap();
        for kind in ["footnote", "endnote"] {
            let xml = part(&bytes, &format!("word/{kind}s.xml"));
            let root = conditional_format_xml::parse(&xml).unwrap();
            let marker = format!("{kind}Ref");
            assert_eq!(root.descendants(&marker).len(), 2);
            let owner = root.descendants("p").into_iter().find(|p| p.descendants(&marker).len() == 2).unwrap();
            assert!(owner.descendants("t").is_empty());
            assert_eq!(owner.descendants("pic").len(), usize::from(variant == "image"));
            let blocks = dto["payload"]["data"]["blocks"].as_array().unwrap();
            let block = blocks.iter().find(|block| block["details"]["noteBodyMarkers"]["kind"] == kind).unwrap();
            let mut found = Vec::new();
            markers(block, &mut found);
            assert_eq!(found.len(), 2);
            assert!(found.iter().all(|item| item["sourceOffset"] == 0));
        }
        model["footnotes"]["foot"]["content"]["blocks"][1]["metadata"]["officeNoteBodyMarkers"]["markers"][0]["offset"] = json!(1);
        assert!(office_writer::export_docx_bytes(&model.to_string()).is_err());
    }
}


#[test]
fn positioned_tabs_keep_footnote_and_endnote_marker_offsets() {
    let mut model = fixture();
    model["metadata"]["documentRevisions"]["changes"] = json!([]);
    let tab = json!({"alignment":2,"relativeTo":"indent","leader":2});
    for (kind, id) in [("footnote", "foot"), ("endnote", "end")] {
        let note = &mut model[format!("{kind}s")][id];
        note["text"] = json!("A😀\t\tNew");
        note["content"]["blocks"][0]["runs"] = json!([
            {"id":format!("{id}-prefix"),"text":"A😀"},
            {"id":format!("{id}-aligned"),"text":"\t","metadata":{"univerTextStyle":{"positionedTab":tab}}},
            {"id":format!("{id}-ordinary"),"text":"\tNew"}
        ]);
    }
    let (bytes, _) = office_writer::export_docx_bytes(&model.to_string()).unwrap();
    let dto = crate::parser::parse_document_bytes(&bytes, "note-tabs.docx").unwrap();
    let data = serde_json::to_value(dto).unwrap();
    for (kind, id) in [("footnote", "foot"), ("endnote", "end")] {
        let xml = part(&bytes, &format!("word/{kind}s.xml"));
        assert!(xml.contains("<w:ptab ") && xml.contains("<w:tab/>"), "{xml}");
        let block = data["payload"]["data"]["blocks"].as_array().unwrap().iter()
            .find(|block| block["details"]["noteBodyMarkers"]["kind"] == kind).unwrap();
        let mut reopened = Vec::new();
        markers(block, &mut reopened);
        assert_eq!(reopened.len(), 2);
        assert_eq!(reopened[0]["id"], format!("{id}-middle"));
        assert_eq!(reopened[0]["sourceOffset"], 5);
        assert_eq!(reopened[1]["sourceOffset"], 8);
        let tabs = block["details"]["inlines"].as_array().unwrap().iter().filter(|run|
            run["sourceFormat"]["positionedTab"].is_object()).collect::<Vec<_>>();
        assert_eq!(tabs.len(), 1);
        assert_eq!(tabs[0]["sourceFormat"]["positionedTab"], tab);
        assert_eq!(tabs[0]["start"], 3);
        assert_eq!(tabs[0]["end"], 4);
    }
}
