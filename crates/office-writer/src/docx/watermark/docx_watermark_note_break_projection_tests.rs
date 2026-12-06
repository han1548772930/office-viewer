//! Real writer/ZIP contracts. Physical Word/PDF results are recorded separately.
use super::{self as projection, PRIVATE};
use office_io_common::conditional_format_xml as native;
use office_io_common::document_watermark::{self as contract, Source as FlowSource, WORD_NS};
use office_io_common::document_watermark_page_flow as flow;
use serde_json::{Value, json};
use std::io::{Cursor, Read};

fn part(bytes: &[u8], name: &str) -> String {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut xml = String::new();
    archive
        .by_name(name)
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    xml
}

fn paragraph(id: &str, text: &str) -> Value {
    json!({
        "id":id, "type":"paragraph",
        "runs":[{"id":format!("{id}-run"), "text":text, "fontFamily":"Arial", "fontSize":11}],
        "style":{"spacingRule":"exact", "lineHeight":20,
            "spaceBefore":0, "spaceAfter":0, "wordWrap":true}
    })
}

fn fixture(kind: &str, height: u32, breaks: usize) -> Value {
    let mut reference = paragraph("reference", "Note reference");
    reference["runs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id":"note-reference", "text":"1",
        "metadata":{"note":{"type":kind, "noteId":"note"}}}));
    let mut blocks = (0..breaks)
        .map(|index| {
            json!({"id":format!("break-{index}"),
        "type":"pageBreak", "runs":[]})
        })
        .collect::<Vec<_>>();
    blocks.push(paragraph("author", &format!("{kind} author")));
    let empty_story = json!({"blocks":[], "runs":[], "paragraphs":[]});
    let mut model = json!({
        "kind":"document", "name":"native-note-breaks", "blocks":[reference],
        "page":{"width":320, "height":height,
            "marginTop":20, "marginBottom":20, "marginLeft":20, "marginRight":20},
        "sectionSetup":{"marginHeader":5, "marginFooter":5},
        "noteSettings":{(kind):{"separator":empty_story,
            "continuationSeparator":empty_story, "continuationNotice":empty_story}},
        (format!("{kind}s")):{"note":{"id":"note", "referenceBlockId":"reference",
            "referenceRunId":"note-reference", "content":{"blocks":blocks}}}
    });
    if kind == "footnote" {
        model["noteSettings"][kind]["columnCount"] = json!(1);
    }
    let projections = (0..breaks)
        .map(|index| {
            // Captured from the shared actual layout fixture (see frontend contract),
            // including its translated note-frame and decoration reservations.
            let available = f64::from(height) - if index == 0 { 120.01 } else { 100.01 };
            let before = if kind == "footnote" {
                f64::from(height) - 50.005
            } else if index == 0 {
                70.005
            } else {
                50.005
            };
            let after = if kind == "footnote" {
                f64::from(height) - if index + 1 == breaks { 40.0 } else { 50.005 }
            } else {
                50.005
            };
            json!({"noteKind":kind, "noteId":"note", "blockId":format!("break-{index}"),
            "beforePageIndex":index, "afterPageIndex":index+1,
            "beforePageNumber":index+1, "afterPageNumber":index+2,
            "columnWidth":280, "availableHeight":available, "beforeTop":before, "afterTop":after,
            "pageWidth":320, "pageHeight":height})
        })
        .collect::<Vec<_>>();
    model["officeDocumentNoteBreakProjections"] = json!(projections);
    model
}

#[test]
fn note_break_projection_uses_real_extents_and_one_native_owner_without_watermark() {
    let mut samples = Vec::new();
    for kind in ["footnote", "endnote"] {
        for height in [200, 400, 800, 1123] {
            for breaks in [1, 2] {
                let model = fixture(kind, height, breaks);
                let before = model.clone();
                let (bytes, warnings) =
                    crate::export_docx_bytes(&model.to_string()).expect("real native note export");
                assert!(warnings.is_empty(), "{warnings:?}");
                assert_eq!(
                    model, before,
                    "derived note geometry must never mutate author content"
                );
                let source = FlowSource::from_xml(&part(&bytes, contract::PART_NAME)).unwrap();
                assert!(
                    source.author.rules.is_empty(),
                    "ordinary note pagination must not invent a watermark rule"
                );
                let owner = format!("word/{kind}s.xml");
                let xml = part(&bytes, &owner);
                assert!(
                    !xml.contains(PRIVATE),
                    "internal source markers must leave the final OPC part"
                );
                let root = native::parse(&xml).unwrap();
                let index = projection::unique_note(&root, kind, 1).unwrap();
                let note = &root.children[index];
                assert_eq!(note.descendants("br").len(), breaks);
                assert_eq!(
                    note.children
                        .iter()
                        .filter(|node| node.is(WORD_NS, "p"))
                        .count(),
                    breaks + 1,
                    "the first marker must share its authored break paragraph, \
                     including namespace attributes"
                );
                let extents = note
                    .children
                    .iter()
                    .filter(|node| node.is(WORD_NS, "p"))
                    .take(breaks)
                    .map(|paragraph| {
                        let properties = paragraph
                            .children
                            .iter()
                            .find(|node| node.is(contract::WORD_NS, "pPr"))
                            .unwrap();
                        let spacing = properties
                            .children
                            .iter()
                            .find(|node| node.is(WORD_NS, "spacing"))
                            .unwrap();
                        assert_eq!(spacing.attribute_ns(WORD_NS, "lineRule"), Some("exact"));
                        spacing
                            .attribute_ns(WORD_NS, "line")
                            .unwrap()
                            .parse::<i64>()
                            .unwrap()
                    })
                    .collect::<Vec<_>>();
                let expected = model["officeDocumentNoteBreakProjections"]
                    .as_array()
                    .unwrap()
                    .iter()
                    .map(|projection| {
                        (projection["availableHeight"].as_f64().unwrap() * 15.0 / 2.0).round()
                            as i64
                    })
                    .collect::<Vec<_>>();
                assert_eq!(extents, expected);
                let inverse = source
                    .page_flows
                    .iter()
                    .find(|inverse| inverse.part_name == owner)
                    .unwrap();
                assert_eq!(
                    inverse.replacements.len(),
                    1,
                    "one whole-note inverse must own all derived paragraphs"
                );
                assert_eq!(inverse.replacements[0].path, vec![index as u32]);
                let restored = flow::restore(&xml, inverse).unwrap().unwrap();
                let author = native::parse(&restored).unwrap();
                assert_eq!(flow::signature(&author), inverse.original_signature);
                assert!(!restored.contains(PRIVATE));
                let original = &author.children[projection::unique_note(&author, kind, 1).unwrap()];
                assert_eq!(original.descendants("br").len(), breaks);
                assert_eq!(
                    original
                        .descendants("t")
                        .iter()
                        .map(|run| run.text.as_str())
                        .collect::<String>(),
                    format!("{kind} author")
                );
                assert!(
                    original
                        .children
                        .iter()
                        .filter(|node| node.is(WORD_NS, "p"))
                        .take(breaks)
                        .all(|paragraph| paragraph
                            .children
                            .iter()
                            .all(|node| !node.is(WORD_NS, "pPr"))),
                    "the inverse restores the native authored break \
                     without derived exact line height"
                );
                if let Ok(directory) = std::env::var("OFFICE_DOCS_NOTE_NATIVE_MATRIX_OUTPUT") {
                    let directory = std::path::Path::new(&directory);
                    std::fs::create_dir_all(directory).unwrap();
                    let id = format!("{kind}-height-{height}-native-breaks-{breaks}");
                    let path = directory.join(format!("{id}.docx"));
                    std::fs::write(&path, &bytes).unwrap();
                    samples.push(
                        json!({"id":id, "path":path, "diagnosticOnly":true, "noteKind":kind,
                "paperHeight":height, "breaks":breaks, "expectedAuthorPhysicalPage":breaks+1}),
                    );
                }
            }
        }
    }
    if let Ok(directory) = std::env::var("OFFICE_DOCS_NOTE_NATIVE_MATRIX_OUTPUT") {
        std::fs::write(
            std::path::Path::new(&directory).join("manifest.json"),
            serde_json::to_vec_pretty(&json!({"diagnosticOnly":true, "cases":samples})).unwrap(),
        )
        .unwrap();
    }
}

#[test]
fn note_break_projection_rejects_foreign_owners_changed_author_nodes_and_stale_geometry() {
    let model = fixture("footnote", 200, 1);
    for (key, value) in [
        ("noteKind", json!("endnote")),
        ("noteId", json!("foreign")),
        ("blockId", json!("author")),
        ("afterPageIndex", json!(0)),
        ("afterPageIndex", json!(2)),
        ("availableHeight", json!(201)),
        ("columnWidth", json!(321)),
        ("beforeTop", json!(201)),
        ("afterPageNumber", json!(0)),
    ] {
        let mut stale = model.clone();
        stale["officeDocumentNoteBreakProjections"][0][key] = value;
        assert!(
            crate::export_docx_bytes(&stale.to_string()).is_err(),
            "foreign or stale {key} must fail"
        );
    }
    let mut stale = model.clone();
    stale["footnotes"]["note"]["content"]["blocks"][0]["type"] = json!("divider");
    assert!(crate::export_docx_bytes(&stale.to_string()).is_err());
    let mut repeated = model;
    let first = repeated["officeDocumentNoteBreakProjections"][0].clone();
    repeated["officeDocumentNoteBreakProjections"]
        .as_array_mut()
        .unwrap()
        .push(first);
    assert!(crate::export_docx_bytes(&repeated.to_string()).is_err());
}

#[test]
fn note_break_projection_inverse_cannot_overwrite_native_author_or_extent_edits() {
    let model = fixture("endnote", 200, 2);
    let (bytes, _) = crate::export_docx_bytes(&model.to_string()).unwrap();
    let source = FlowSource::from_xml(&part(&bytes, contract::PART_NAME)).unwrap();
    let inverse = source
        .page_flows
        .iter()
        .find(|inverse| inverse.part_name == "word/endnotes.xml")
        .unwrap();
    let xml = part(&bytes, "word/endnotes.xml");
    for edited in [
        xml.replace("endnote author", "native author edit"),
        xml.replace("w:line=\"600\"", "w:line=\"601\""),
        xml.replace("w:id=\"1\"", "w:id=\"99\""),
    ] {
        assert_ne!(edited, xml);
        assert!(
            flow::restore(&edited, inverse).unwrap().is_none(),
            "a native edit must keep the actual native flow"
        );
    }
}

#[test]
fn note_break_projection_keeps_custom_marker_runs_and_nested_control_owners() {
    let mut model = fixture("footnote", 200, 1);
    model["footnotes"]["note"]["customMark"] = json!("*😀");
    model["contentControls"] = json!([{
        "id":"note-control", "type":"richText", "placement":"block",
        "blockId":"author", "startOffset":0, "endOffset":15,
        "blockRange":{"blockIds":["author"]}
    }]);
    let (bytes, warnings) = crate::export_docx_bytes(&model.to_string()).unwrap();
    assert!(warnings.is_empty(), "{warnings:?}");
    let source = FlowSource::from_xml(&part(&bytes, contract::PART_NAME)).unwrap();
    let xml = part(&bytes, "word/footnotes.xml");
    assert!(xml.contains("*😀"));
    let inverse = source
        .page_flows
        .iter()
        .find(|inverse| inverse.part_name == "word/footnotes.xml")
        .unwrap();
    let restored = flow::restore(&xml, inverse).unwrap().unwrap();
    let root = native::parse(&restored).unwrap();
    assert_eq!(root.descendants("sdt").len(), 1);
    assert!(restored.contains("*😀"));
    assert!(restored.contains("footnote author"));
}
