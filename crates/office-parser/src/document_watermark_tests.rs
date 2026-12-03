//! Deferred writer -> OPC -> verified projection removal -> Duke contracts.
//! These drafts are not browser/Word or actual physical-pagination acceptance.
use std::io::{Cursor, Read, Write};
use std::collections::BTreeMap;
use office_io_common::{chart_xml, document_watermark::{self as contract, Source}, sheet_watermark::{Watermark, author_fingerprint}};
use serde_json::{Value, json};
use zip::{ZipArchive, ZipWriter, write::SimpleFileOptions};

#[path = "document_watermark_page_flow_tests.rs"]
mod page_flow_tests;
#[path = "document_watermark_package_proof_tests.rs"]
mod package_proof_tests;

const PNG: &str = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==";
fn watermark() -> Value { json!({ "version": 1, "type": "text", "config": { "text": { "content": "作者中文😀", "fontSize": 18, "color": "#aaaaaa", "bold": false, "italic": false,
    "direction": "ltr", "x": -0.25, "y": 36.125, "repeat": true, "spacingX": 0, "spacingY": 0, "rotate": -25, "opacity": 0.25 } } }) }
fn paragraph(id: &str, text: &str) -> Value { json!({ "id": id, "type": "paragraph", "runs": [{ "text": text, "bold": true, "fontFamily": "Arial", "fontSize": 11 }], "metadata": {}, "style": {} }) }
fn model(scope: Value) -> Value {
    let watermark = watermark();
    let author: Watermark = serde_json::from_value(watermark.clone()).unwrap();
    json!({ "kind": "document", "name": "native-watermark", "blocks": [paragraph("body", "A😀 current text"),
        { "id": "second", "type": "sectionBreak", "runs": [], "style": {}, "metadata": {}, "sectionBreak": { "type": "nextPage" } }, paragraph("tail", "Tail")],
      "page": { "width": 400, "height": 300, "marginTop": 30, "marginBottom": 30, "marginLeft": 30, "marginRight": 30 },
      "sectionHeaderFooters": { "first": { "header": "Native Header", "footer": "Footer", "linkToPrevious": false, "differentFirstPage": true, "differentOddEven": true }, "second": { "linkToPrevious": true } },
      "watermark": { "version": 1, "rules": [{ "id": "author", "scope": scope, "layer": "behindText", "watermark": watermark }] },
      "officeDocumentWatermarkTiles": [{ "ruleId": "author", "tile": { "source": format!("data:image/png;base64,{PNG}"), "width": 40.5, "height": 20.25, "offsetX": -0.25, "offsetY": 36.125, "repeat": true,
        "authorFingerprint": author_fingerprint(&author).unwrap() } }] })
}
fn export(model: &Value) -> Vec<u8> { office_writer::export_docx_bytes(&model.to_string()).unwrap().0 }
fn part(bytes: &[u8], name: &str) -> String { let mut archive = ZipArchive::new(Cursor::new(bytes)).unwrap(); let mut text = String::new(); archive.by_name(name).unwrap().read_to_string(&mut text).unwrap(); text }
fn restore(bytes: &[u8]) -> super::DocumentWatermarkRestoration { super::restore(&mut ZipArchive::new(Cursor::new(bytes)).unwrap()).unwrap() }
fn reopen(bytes: &[u8]) -> Value { serde_json::to_value(crate::parser::parse_office_bytes(bytes, "author.docx").unwrap()).unwrap()["payload"]["data"].clone() }
fn rewrite(bytes: &[u8], changes: BTreeMap<String, Vec<u8>>, rename: Option<(&str, &str)>) -> Vec<u8> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).unwrap(); let mut output = ZipWriter::new(Cursor::new(Vec::new())); let mut changes = changes;
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap(); let name = entry.name().unwrap().into_owned();
        if entry.is_dir() { continue; }
        let mut data = changes.remove(name.as_str()).unwrap_or_default();
        if data.is_empty() { entry.read_to_end(&mut data).unwrap(); }
        let target = rename.filter(|(source, _)| *source == name).map(|(_, target)| target).unwrap_or(&name);
        output.start_file(target, SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated)).unwrap(); output.write_all(&data).unwrap();
    }
    assert!(changes.is_empty()); output.finish().unwrap().into_inner()
}
#[test]
fn native_doc_headers_have_real_anchored_tiles_and_restore_author_without_duplicate_duke_images() {
    let bytes = export(&model(json!({ "kind": "document" }))); let source = Source::from_xml(&part(&bytes, contract::PART_NAME)).unwrap();
    assert_eq!(source.projections.len(), 6); assert_eq!(source.story_associations.len(), 6);
    let header = part(&bytes, "word/header1.xml"); assert!(header.contains("<wp:anchor") && header.contains("<a:tile") && header.contains("dpi=\"96\""));
    assert!(header.contains("relativeFrom=\"page\"") && header.contains("behindDoc=\"1\""));
    let restored = restore(&bytes); let sanitized = restored.sanitized_package.unwrap();
    assert_eq!(restored.watermark.unwrap()["author"]["rules"][0]["id"], "author");
    assert!(!part(&sanitized, "word/header1.xml").contains("<w:drawing"));
    assert!(!part(&sanitized, "word/_rels/header1.xml.rels").contains("rIdOfficeWatermark"));
    let document = chart_xml::parse(&part(&sanitized, "word/document.xml")).unwrap();
    let mut original = model(json!({ "kind": "document" }));
    original.as_object_mut().unwrap().remove("watermark");
    original.as_object_mut().unwrap().remove("officeDocumentWatermarkTiles");
    let original_document = chart_xml::parse(&part(&export(&original), "word/document.xml")).unwrap();
    assert_eq!(contract::native_signature(&document), contract::native_signature(&original_document));
    assert_eq!(document.descendants("headerReference").into_iter().filter(|node| node.namespace.as_deref() == Some(contract::WORD_NS)).count(), 3);
    let reopened = reopen(&bytes); assert_eq!(reopened["documentWatermark"]["author"]["rules"][0]["id"], "author");
    assert!(reopened["customXmlParts"].as_array().is_none_or(|parts| !parts.iter().any(|part| part["partName"] == contract::PART_NAME)));
    assert!(!reopened["blocks"].to_string().contains("Office Studio Author Watermark"));
}
#[test]
fn dedicated_projection_runs_allow_only_namespaces_and_ignorable_declarations() {
    let namespaces = format!(
        "xmlns:w=\"{}\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:ext=\"urn:office-test\"",
        contract::WORD_NS,
    );
    for (attributes, expected) in [
        ("", true),
        ("mc:Ignorable=\"ext\"", true),
        ("w:rsidR=\"12345678\"", false),
        ("ext:author=\"retained\"", false),
        ("mc:MustUnderstand=\"ext\"", false),
        ("mc:Ignorable=\"ext\" w:rsidR=\"12345678\"", false),
    ] {
        let source = format!("<w:r {namespaces} {attributes}/>");
        let native = chart_xml::parse(&source).expect("projection run XML should parse");
        assert_eq!(super::dedicated_projection_run_attributes(&native), expected,
            "author or processing attributes must retain their original run: {attributes}");
    }
}
#[test]
fn current_native_drawing_or_media_changes_and_deletion_override_the_whole_stale_author_rule() {
    let bytes = export(&model(json!({ "kind": "document" })));
    for changed in [part(&bytes, "word/header1.xml").replace("behindDoc=\"1\"", "behindDoc=\"0\""), part(&bytes, "word/header1.xml").replace("<w:drawing ", "<w:unverifiedDrawing ").replace("</w:drawing>", "</w:unverifiedDrawing>")] {
        let edited = rewrite(&bytes, BTreeMap::from([("word/header1.xml".into(), changed.into_bytes())]), None); let result = restore(&edited);
        assert_eq!(result.watermark.unwrap()["author"]["rules"], json!([])); assert!(result.warnings.iter().any(|message| message.contains("NATIVE_CHANGED")));
        assert!(result.sanitized_package.is_none());
    }
    let mut png = vec![0u8; 34]; png[..8].copy_from_slice(b"\x89PNG\r\n\x1a\n");
    let edited = rewrite(&bytes, BTreeMap::from([("word/media/officeDocumentWatermark1.png".into(), png)]), None);
    assert_eq!(restore(&edited).watermark.unwrap()["author"]["rules"], json!([]));
}
#[test]
fn verified_unique_opc_relocation_keeps_current_part_identity_and_does_not_depend_on_xml_suffix() {
    let bytes = export(&model(json!({ "kind": "section", "sectionId": "first" })));
    // Same-directory relocation changes no media relationship bases.
    let document_rels = part(&bytes, "word/_rels/document.xml.rels").replace("header1.xml", "relocated-header.data");
    let types = part(&bytes, "[Content_Types].xml").replace("/word/header1.xml", "/word/relocated-header.data");
    let stage = rewrite(&bytes, BTreeMap::from([("word/_rels/document.xml.rels".into(), document_rels.into_bytes()), ("[Content_Types].xml".into(), types.into_bytes())]), Some(("word/header1.xml", "word/relocated-header.data")));
    let stage = rewrite(&stage, BTreeMap::new(), Some(("word/_rels/header1.xml.rels", "word/_rels/relocated-header.data.rels")));
    let restored = restore(&stage); assert_eq!(restored.watermark.unwrap()["projections"][0]["partName"], "word/relocated-header.data"); assert!(restored.warnings.is_empty());
}
#[test]
fn physical_page_drawing_anchors_to_a_real_new_paragraph_without_using_logical_page_fields() {
    let mut input = model(json!({ "kind": "pages", "startPage": 2, "endPage": 2 }));
    input["officeDocumentWatermarkPageAnchors"] = json!({ "anchors": [{ "ruleId": "author", "pageIndex": 1, "sectionId": "second", "width": 400, "height": 300, "blockId": "tail", "offset": 0, "owner": "document" }], "unprojectedPages": [] });
    let bytes = export(&input); let document = part(&bytes, "word/document.xml"); let source = Source::from_xml(&part(&bytes, contract::PART_NAME)).unwrap();
    assert_eq!(source.projections.len(), 1); assert_eq!(source.projections[0].part_name, "word/document.xml"); assert!(source.unprojected_rules.is_empty());
    assert!(document.contains("<w:t xml:space=\"preserve\">A😀 current text</w:t>")); assert!(!document.contains("IF PAGE"));
    let root = chart_xml::parse(&document).unwrap(); assert_eq!(root.descendants("drawing").len(), 1);
    let sanitized = restore(&bytes).sanitized_package.unwrap(); assert!(!part(&sanitized, "word/document.xml").contains("<w:drawing"));
    input["officeDocumentWatermarkPageAnchors"]["anchors"][0]["blockId"] = json!("body"); input["officeDocumentWatermarkPageAnchors"]["anchors"][0]["offset"] = json!(2);
    assert!(office_writer::export_docx_bytes(&input.to_string()).is_err());
}
#[test]
fn stale_tiles_unknown_owners_and_missing_native_paragraphs_cannot_publish_partial_output() {
    let mut input = model(json!({ "kind": "document" })); input["watermark"]["rules"][0]["watermark"]["config"]["text"]["content"] = json!("changed");
    assert!(office_writer::export_docx_bytes(&input.to_string()).is_err());
    for (owner, block) in [("unknown", "body"), ("document", "missing"), ("footnotes", "body")] {
        let mut input = model(json!({ "kind": "pages", "startPage": 1, "endPage": 1 }));
        input["officeDocumentWatermarkPageAnchors"] = json!({ "anchors": [{ "ruleId": "author", "pageIndex": 0, "sectionId": "first", "width": 400, "height": 300, "blockId": block, "offset": 0, "owner": owner }], "unprojectedPages": [] });
        assert!(office_writer::export_docx_bytes(&input.to_string()).is_err());
    }
}
#[test]
fn parity_blank_pages_are_explicitly_unprojected_and_preserved_in_author_source() {
    let mut input = model(json!({ "kind": "pages", "startPage": 2, "endPage": 2 }));
    input["officeDocumentWatermarkPageAnchors"] = json!({ "anchors": [], "unprojectedPages": [{ "ruleId": "author", "pageIndex": 1, "reason": "parityBlank" }] });
    let (bytes, warnings) = office_writer::export_docx_bytes(&input.to_string()).unwrap();
    assert!(warnings.iter().any(|warning| warning.code == "DOCX_WATERMARK_PHYSICAL_PAGE_UNPROJECTED"));
    let source = Source::from_xml(&part(&bytes, contract::PART_NAME)).unwrap(); assert_eq!(source.unprojected_rules, vec!["author"]);
    assert_eq!(restore(&bytes).watermark.unwrap()["author"]["rules"][0]["scope"]["kind"], "pages");
}
#[test]
fn external_native_text_or_section_geometry_changes_invalidate_physical_page_scopes_without_deleting_native_art() {
    let mut input = model(json!({ "kind": "pages", "startPage": 2, "endPage": 2 }));
    input["officeDocumentWatermarkPageAnchors"] = json!({ "anchors": [{ "ruleId": "author", "pageIndex": 1, "sectionId": "second", "width": 400, "height": 300, "blockId": "tail", "offset": 0, "owner": "document" }], "unprojectedPages": [] });
    let bytes = export(&input);
    assert_eq!(restore(&bytes).watermark.unwrap()["author"]["rules"].as_array().unwrap().len(), 1);
    let original = part(&bytes, "word/document.xml");
    for changed in [original.replace("A😀 current text", "Current native text changed"), original.replace("w:w=\"6000\"", "w:w=\"9000\"")] {
        assert_ne!(changed, original);
        let edited = rewrite(&bytes, BTreeMap::from([("word/document.xml".into(), changed.into_bytes())]), None);
        let restored = restore(&edited); assert_eq!(restored.watermark.unwrap()["author"]["rules"], json!([]));
        assert!(restored.sanitized_package.is_none()); assert!(part(&edited, "word/document.xml").contains("<w:drawing"));
    }
}
#[test]
fn inherited_rich_headers_copy_complete_native_field_events_before_adding_distinct_section_watermarks() {
    let mut input = model(json!({ "kind": "document" }));
    let mut header = paragraph("header-block", "2026");
    header["metadata"] = json!({ "documentTextFields": { "version": 1, "fields": [{ "id": "header-date", "field": "DATE", "instruction": " DATE ",
        "cachedResult": "2026", "startOffset": 0, "endOffset": 4, "locked": true, "containsNestedFields": false }] } });
    input["sectionHeaderFooters"]["first"]["header"] = json!("2026");
    input["sectionHeaderFooters"]["first"]["storyContent"] = json!({ "header": { "blocks": [header] } });
    let bytes = export(&input);
    let first = part(&bytes, "word/header1.xml"); let inherited = part(&bytes, "word/header7.xml");
    for native in [&first, &inherited] {
        let root = chart_xml::parse(native).unwrap();
        assert!(native.contains("DATE"));
        assert!(root.descendants("fldChar").into_iter().any(|node| matches!(node.attribute_ns(contract::WORD_NS, "fldLock"), Some("true" | "1"))));
        assert!(native.contains("2026"));
        assert_eq!(root.descendants("drawing").into_iter().filter(|node| node.namespace.as_deref() == Some(contract::WORD_NS)).count(), 1);
    }
    assert_ne!(first, inherited); // The author drawing/relationship identities belong to each part.
    let restored = restore(&bytes); assert_eq!(restored.watermark.unwrap()["author"]["rules"].as_array().unwrap().len(), 1);
}
