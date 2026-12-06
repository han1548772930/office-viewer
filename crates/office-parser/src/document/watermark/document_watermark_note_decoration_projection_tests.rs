//! Real writer/ZIP/parser contracts for complete special-story inverse.
use super::{
    PNG, anchor, baseline, compare_parts, export, full_inverse, paragraph, part, plain, sanitized,
    set_anchors, source, stale_preserves_native, visible, word_nodes, xml_change,
};
use office_io_common::chart_xml;
use office_io_common::conditional_format_xml as native;
use office_io_common::document_custom_xml as opc;
use office_io_common::document_watermark as contract;
use office_io_common::document_watermark_page_flow as flow;
use serde_json::{Value, json};
use std::collections::BTreeMap;
use std::io::{Cursor, Read};
use zip::ZipArchive;

fn native_story_graph(bytes: &[u8], story: &str) -> String {
    let relations = native::parse(&part(bytes, &opc::relationship_part(story))).unwrap();
    let mut links = BTreeMap::new();
    for relation in &relations.children {
        let id = relation.attribute_ns("", "Id").unwrap();
        let kind = relation.attribute_ns("", "Type").unwrap();
        let target = relation.attribute_ns("", "Target").unwrap();
        let value = if relation.attribute_ns("", "TargetMode") == Some("External") {
            format!("{kind}|external|{target}")
        } else {
            let name = opc::resolve_target(story, target).unwrap();
            let mut archive = ZipArchive::new(Cursor::new(bytes)).unwrap();
            let mut data = Vec::new();
            archive
                .by_name(&name)
                .unwrap()
                .read_to_end(&mut data)
                .unwrap();
            format!(
                "{kind}|{name}|{}",
                office_io_common::sheet_watermark::media_fingerprint(&data)
            )
        };
        links.insert(id.to_owned(), value);
    }
    fn resolve(node: &mut native::Element, links: &BTreeMap<String, String>) {
        let names = node
            .attribute_namespaces
            .iter()
            .filter(|(_, namespace)| namespace.as_str() == contract::REL_NS)
            .map(|(name, _)| name.clone())
            .collect::<Vec<_>>();
        for name in names {
            let id = node.attrs.get_mut(&name).unwrap();
            *id = links
                .get(id)
                .expect("each native drawing relationship must resolve to its current resource")
                .clone();
        }
        for child in &mut node.children {
            resolve(child, links);
        }
    }
    let mut root = native::parse(&part(bytes, story)).unwrap();
    resolve(&mut root, &links);
    flow::signature(&root)
}

fn fixture() -> Value {
    let mut input = plain();
    input["blocks"][0]["runs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id":"note-reference", "text":"1",
        "metadata":{"note":{"type":"footnote", "noteId":"note"}}}));
    input["footnotes"] = json!({"note":{"id":"note", "referenceBlockId":"body", "referenceRunId":"note-reference",
        "content":{"blocks":[paragraph("note-author", "Note author")]}}});
    input["noteSettings"] = json!({"footnote":{
        "separator":{"blocks":[paragraph("separator-one", "First separator"), paragraph("separator-two", "A😀BC")]},
        "continuationSeparator":{"blocks":[paragraph("empty-continuation", "")]},
        "continuationNotice":{"blocks":[paragraph("empty-notice", "")]}}});
    let mut selected = anchor("note-author", 0, 1, "footnotes");
    selected["carrier"] = json!("headerPageField");
    selected["headerStory"] = json!("header");
    selected["pageNumber"] = json!(2);
    selected["noteDecorationSource"] = json!({"noteKind":"footnote", "noteId":"note", "decoration":"separator",
        "sourcePageIndex":2, "sourcePageNumber":3, "physicalPageDelta":-1, "pageNumberDelta":-1});
    selected["noteReferenceSource"] = json!({"noteKind":"footnote", "noteId":"note", "referenceBlockId":"body",
        "referenceRunId":"note-reference", "sourcePageIndex":0, "sourcePageNumber":1, "physicalPageDelta":1, "pageNumberDelta":1});
    set_anchors(&mut input, vec![selected]);
    input["officeDocumentWatermarkPageAnchors"]["noteDecorationProjections"] = json!([{
        "noteKind":"footnote", "noteId":"note", "decoration":"separator", "fragments":[
            {"pageIndex":0, "pageNumber":1, "lineTop":20, "height":140, "blockId":"separator-one", "offset":0},
            {"pageIndex":1, "pageNumber":2, "lineTop":20, "height":160, "blockId":"separator-two", "offset":0}]}]);
    input
}

#[test]
fn complete_separator_invocation_keeps_one_normal_note_and_restores_both_author_stories() {
    let input = fixture();
    let bytes = export(&input);
    full_inverse(&bytes);
    let root = chart_xml::parse(&part(&bytes, "word/footnotes.xml")).unwrap();
    let notes = word_nodes(&root, "footnote");
    let normal = notes
        .iter()
        .find(|note| note.attribute_ns(contract::WORD_NS, "id") == Some("1"))
        .unwrap();
    assert_eq!(visible(normal), "First separatorA😀BCNote author");
    assert_eq!(word_nodes(normal, "footnoteRef").len(), 1);
    for special in notes
        .iter()
        .filter(|note| note.attribute_ns(contract::WORD_NS, "type").is_some())
    {
        assert_eq!(visible(special), "");
        assert_eq!(word_nodes(special, "vanish").len(), 1);
    }
    let retained = source(&bytes);
    let flow = retained
        .page_flows
        .iter()
        .find(|flow| flow.part_name == "word/footnotes.xml")
        .unwrap();
    assert!(flow.replacements.iter().all(|patch| patch.path.len() == 1));
    compare_parts(
        &sanitized(&bytes),
        &baseline(&input),
        &["word/document.xml", "word/footnotes.xml"],
    );
    stale_preserves_native(
        &bytes,
        "word/footnotes.xml",
        part(&bytes, "word/footnotes.xml").replace("A😀BC", "Office author change"),
    );
    stale_preserves_native(
        &bytes,
        "word/settings.xml",
        xml_change(&part(&bytes, "word/settings.xml")),
    );
}

#[test]
fn decoration_projection_rejects_foreign_note_source_surrogate_and_unrequested_overflow() {
    for change in ["note", "source", "surrogate", "page"] {
        let mut input = fixture();
        let flow = &mut input["officeDocumentWatermarkPageAnchors"]["noteDecorationProjections"][0];
        match change {
            "note" => flow["noteId"] = json!("missing"),
            "source" => flow["fragments"][1]["blockId"] = json!("note-author"),
            "surrogate" => flow["fragments"][1]["offset"] = json!(2),
            _ => {
                flow["fragments"][0]["pageIndex"] = json!(5);
                flow["fragments"][1]["pageIndex"] = json!(6);
            }
        }
        let error = office_writer::export_docx_bytes(&input.to_string()).unwrap_err();
        assert!(
            error.message.contains("note decoration"),
            "{change}: {error}"
        );
    }
}

#[test]
fn shared_separator_invocations_keep_author_images_controls_and_local_fields_distinct() {
    let mut input = fixture();
    input["blocks"][0]["runs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id":"second-reference", "text":"2",
        "metadata":{"note":{"type":"footnote", "noteId":"second-note"}}}));
    input["footnotes"]["second-note"] = json!({"id":"second-note", "referenceBlockId":"body", "referenceRunId":"second-reference",
        "content":{"blocks":[paragraph("second-author", "Second note")]}});
    let mut second_projection =
        input["officeDocumentWatermarkPageAnchors"]["noteDecorationProjections"][0].clone();
    second_projection["noteId"] = json!("second-note");
    second_projection["fragments"][0]["pageIndex"] = json!(3);
    second_projection["fragments"][0]["pageNumber"] = json!(4);
    second_projection["fragments"][1]["pageIndex"] = json!(4);
    second_projection["fragments"][1]["pageNumber"] = json!(5);
    input["officeDocumentWatermarkPageAnchors"]["noteDecorationProjections"]
        .as_array_mut()
        .unwrap()
        .push(second_projection);
    input["noteSettings"]["footnote"]["separator"]["blocks"].as_array_mut().unwrap().push(json!({"id":"separator-image", "type":"image", "runs":[],
        "metadata":{"image":{"src":format!("data:image/png;base64,{PNG}"), "alt":"Separator image", "width":20, "height":20}}}));
    input["metadata"]["officeBookmarks"] = json!({"version":1,"bookmarks":[{"id":"separator-bookmark", "name":"Separator_book",
        "host":{"kind":"noteDecoration","noteKind":"footnote","decoration":"separator"},
        "start":{"blockId":"separator-one", "offset":0}, "end":{"blockId":"separator-one", "offset":15}}]});
    input["noteSettings"]["footnote"]["separator"]["blocks"][1]["metadata"]["documentTextFields"] = json!({"version":1,"fields":[{
        "id":"separator-field", "field":"REF", "instruction":" REF Separator_book \\h ", "cachedResult":"A😀BC", "startOffset":0, "endOffset":5}]});
    input["contentControls"] = json!([{"id":"separator-control", "type":"richText", "placement":"block", "blockId":"separator-one",
        "startOffset":0, "endOffset":15, "alias":"Author separator"}]);
    let bytes = export(&input);
    full_inverse(&bytes);
    let root = chart_xml::parse(&part(&bytes, "word/footnotes.xml")).unwrap();
    let notes = word_nodes(&root, "footnote")
        .into_iter()
        .filter(|note| note.attribute_ns(contract::WORD_NS, "type").is_none())
        .collect::<Vec<_>>();
    assert_eq!(notes.len(), 2);
    let mut image_ids = std::collections::BTreeSet::new();
    let mut control_ids = std::collections::BTreeSet::new();
    for note in notes {
        assert_eq!(
            word_nodes(note, "footnoteRef").len(),
            1,
            "the author note retains its one real reference marker"
        );
        assert_eq!(
            word_nodes(note, "sdt").len(),
            1,
            "each actual separator invocation keeps its author control"
        );
        assert!(
            control_ids.insert(
                word_nodes(word_nodes(note, "sdtPr")[0], "id")[0]
                    .attribute_ns(contract::WORD_NS, "val")
                    .unwrap()
                    .to_owned()
            )
        );
        assert_eq!(note.descendants("docPr").len(), 1);
        assert!(
            image_ids.insert(
                note.descendants("docPr")[0]
                    .attribute_ns("", "id")
                    .unwrap()
                    .to_owned()
            ),
            "copied drawings need globally distinct native IDs"
        );
        let instruction = word_nodes(note, "instrText")
            .iter()
            .map(|node| node.text.as_str())
            .collect::<String>();
        let target = instruction.trim().split_whitespace().nth(1).unwrap();
        assert!(
            word_nodes(note, "bookmarkStart")
                .iter()
                .any(|bookmark| bookmark.attribute_ns(contract::WORD_NS, "name") == Some(target)),
            "each copied REF must target the local copied author range: {instruction}"
        );
    }
    let clean = sanitized(&bytes);
    let base = baseline(&input);
    compare_parts(&clean, &base, &["word/document.xml"]);
    assert_eq!(
        native_story_graph(&clean, "word/footnotes.xml"),
        native_story_graph(&base, "word/footnotes.xml"),
        "separate exports can allocate different rIds; their guarded inverse and complete author story/resource graph must agree"
    );
}

#[test]
fn absent_header_footer_stories_use_minimum_carriers_and_explicit_author_spacing_stays_intact() {
    let mut input = plain();
    input["sectionHeaderFooters"] = json!({"first":{"header":"", "footer":""}});
    let bytes = baseline(&input);
    for path in ["word/header1.xml", "word/footer2.xml"] {
        let xml = part(&bytes, path);
        let root = chart_xml::parse(&xml).unwrap();
        assert_eq!(
            word_nodes(&root, "spacing")[0].attribute_ns(contract::WORD_NS, "line"),
            Some("1")
        );
        assert_eq!(
            word_nodes(&root, "sz")[0].attribute_ns(contract::WORD_NS, "val"),
            Some("2")
        );
    }
    let mut author = paragraph("author-empty-header", "");
    author["style"] = json!({"spacingRule":"exact", "lineHeight":31, "spaceBefore":4});
    input["sectionHeaderFooters"]["first"]["storyContent"] = json!({"header":{"blocks":[author]}});
    let bytes = baseline(&input);
    let root = chart_xml::parse(&part(&bytes, "word/header1.xml")).unwrap();
    assert_eq!(
        word_nodes(&root, "spacing")[0].attribute_ns(contract::WORD_NS, "line"),
        Some("465")
    );
    assert_eq!(
        word_nodes(&root, "spacing")[0].attribute_ns(contract::WORD_NS, "before"),
        Some("60")
    );
}
