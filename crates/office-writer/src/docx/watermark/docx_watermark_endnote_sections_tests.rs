//! Real native writer, body inverse and multi-section ownership contracts.
use std::collections::BTreeSet;
use std::io::{Cursor, Read};

use office_io_common::document_watermark::{self as contract, Source, WORD_NS};
use office_io_common::{conditional_format_xml as native, document_watermark_page_flow as flow};
use serde_json::{Value, json};

use super::super::super::section_geometry;

fn part(bytes: &[u8], name: &str) -> String {
    let mut archive =
        zip::ZipArchive::new(Cursor::new(bytes)).expect("complete native OPC package");
    let mut xml = String::new();
    archive
        .by_name(name)
        .expect("native XML part")
        .read_to_string(&mut xml)
        .expect("UTF-8 native XML");
    xml
}

fn paragraph(id: &str, text: &str) -> Value {
    json!({"id":id, "type":"paragraph", "runs":[{"id":format!("{id}-run"),
        "text":text, "fontFamily":"Arial", "fontSize":11}], "style":{
        "spacingRule":"exact", "lineHeight":20, "spaceBefore":0, "spaceAfter":0}})
}

fn fixture(columns: usize, height: u32, breaks: usize) -> Value {
    let mut reference = paragraph("reference", "Note reference");
    reference["runs"]
        .as_array_mut()
        .expect("author runs")
        .push(json!({
        "id":"note-reference", "text":"1", "metadata":{"note":{
            "type":"endnote", "noteId":"note"}}}));
    let mut blocks = (0..breaks)
        .map(|index| {
            json!({"id":format!("break-{index}"),
        "type":"pageBreak", "runs":[]})
        })
        .collect::<Vec<_>>();
    blocks.push(paragraph("author", "endnote author"));
    let projections = (0..breaks)
        .map(|index| {
            // The shared frontend geometry wraps "Note reference" into two
            // body lines in three columns. Its auxiliary note frame is still
            // full width; consume the captured before-side extent exactly.
            let first_top = if columns == 3 { 90.005 } else { 70.005 };
            let first_reserved = if columns == 3 { 140.01 } else { 120.01 };
            json!({
        "noteKind":"endnote", "noteId":"note", "blockId":format!("break-{index}"),
        "beforePageIndex":index, "afterPageIndex":index+1,
        "beforePageNumber":index+1, "afterPageNumber":index+2,
        "columnWidth":280, "availableHeight":f64::from(height)-if index==0{first_reserved}else{100.01},
        "beforeTop":if index==0{first_top}else{50.005}, "afterTop":50.005,
        "pageWidth":320, "pageHeight":height})
        })
        .collect::<Vec<_>>();
    json!({"kind":"document", "name":"fullwidth-endnotes", "blocks":[reference],
        "page":{"width":320,"height":height,"marginTop":20,"marginBottom":20,
            "marginLeft":20,"marginRight":20},
        "sectionSetup":{"marginHeader":5,"marginFooter":5,"columnCount":columns,"columnGap":48},
        "noteSettings":{"endnote":{"separator":{"blocks":[]},
            "continuationSeparator":{"blocks":[]},"continuationNotice":{"blocks":[]}}},
        "endnotes":{"note":{"id":"note","referenceBlockId":"reference",
            "referenceRunId":"note-reference","content":{"blocks":blocks}}},
        "officeDocumentNoteBreakProjections":projections})
}

fn export(input: &Value) -> Vec<u8> {
    let (bytes, warnings) =
        crate::export_docx_bytes(&input.to_string()).expect("real native writer");
    assert!(
        warnings.is_empty(),
        "fresh native model must export without diagnostics: {warnings:?}"
    );
    bytes
}

fn record_native_section_case(id: &str, bytes: &[u8], expected: Value) {
    let Ok(directory) = std::env::var("OFFICE_DOCS_ENDNOTE_SECTION_NATIVE_OUTPUT") else {
        return;
    };
    std::fs::create_dir_all(&directory).expect("native section diagnostic directory");
    let path = std::path::Path::new(&directory).join(format!("{id}.docx"));
    std::fs::write(&path, bytes).expect("real native section DOCX");
    let mut case = expected;
    case["id"] = json!(id);
    case["path"] = json!(path);
    case["diagnosticOnly"] = json!(true);
    case["nativeWriter"] = json!(true);
    case["noteKind"] = json!("endnote");
    std::fs::write(
        std::path::Path::new(&directory).join(format!("{id}.case.json")),
        serde_json::to_vec_pretty(&case).expect("native section diagnostic metadata"),
    )
    .expect("native section diagnostic case");
}

fn section_counts(xml: &str) -> Vec<usize> {
    let root = native::parse(xml).expect("native XML");
    root.descendants("sectPr")
        .iter()
        .filter(|node| node.namespace == WORD_NS)
        .map(|section| {
            section
                .children
                .iter()
                .find(|node| node.is(WORD_NS, "cols"))
                .and_then(|node| node.attribute_ns(WORD_NS, "num"))
                .and_then(|value| value.parse().ok())
                .unwrap_or(1)
        })
        .collect()
}

#[test]
fn real_endnote_export_preserves_body_columns_and_restores_one_complete_author_body() {
    let mut samples = Vec::new();
    for columns in [2, 3] {
        for height in [200, 400, 800, 1123] {
            for breaks in [1, 2] {
                let input = fixture(columns, height, breaks);
                let before = input.clone();
                let bytes = export(&input);
                assert_eq!(input, before, "projection must not mutate author state");
                let xml = part(&bytes, "word/document.xml");
                assert_eq!(section_counts(&xml), vec![columns, 1]);
                assert!(
                    !xml.contains("suppressEndnotes"),
                    "native section uses noEndnote"
                );
                let settings_xml = part(&bytes, "word/settings.xml");
                let settings = native::parse(&settings_xml).expect("native settings");
                let mode = settings
                    .descendants("compatSetting")
                    .into_iter()
                    .find(|node| node.attribute_ns(WORD_NS, "name") == Some("compatibilityMode"))
                    .expect("selective full-width note compatibility mode");
                assert_eq!(mode.attribute_ns(WORD_NS, "val"), Some("15"));
                let root = native::parse(&xml).expect("projected native document");
                let body = root
                    .children
                    .iter()
                    .find(|node| node.is(WORD_NS, "body"))
                    .unwrap();
                let section = body.children.last().unwrap();
                assert!(section.is(WORD_NS, "sectPr"));
                let native_start = section
                    .children
                    .iter()
                    .find(|node| node.is(WORD_NS, "type"))
                    .and_then(|node| node.attribute_ns(WORD_NS, "val"));
                let note_xml = part(&bytes, "word/endnotes.xml");
                let note_root = native::parse(&note_xml).expect("projected native notes");
                if breaks == 2 {
                    assert_eq!(native_start, Some("nextPage"));
                    assert_eq!(root.descendants("p").len(), 1 + breaks);
                    for (index, paragraph) in body.children[1..=breaks].iter().enumerate() {
                        let [properties] = paragraph.children.as_slice() else {
                            panic!("a carrier must have no body text or actions");
                        };
                        assert!(paragraph.is(WORD_NS, "p") && properties.is(WORD_NS, "pPr"));
                        assert_eq!(
                            properties
                                .children
                                .iter()
                                .find(|node| node.is(WORD_NS, "pageBreakBefore"))
                                .and_then(|node| node.attribute_ns(WORD_NS, "val")),
                            Some(if index == 0 { "0" } else { "1" }),
                        );
                    }
                    assert!(note_root.descendants("br").is_empty());
                    let note = note_root
                        .children
                        .iter()
                        .find(|node| node.attribute_ns(WORD_NS, "id") == Some("1"))
                        .expect("same native endnote identity");
                    assert_eq!(note.children.len(), 1);
                    assert_eq!(note.children[0].descendants("endnoteRef").len(), 1);
                    assert_eq!(note.children[0].descendants("t")[0].text, "endnote author");
                } else {
                    assert_eq!(native_start, Some("continuous"));
                    assert_eq!(root.descendants("p").len(), 1);
                    assert_eq!(note_root.descendants("br").len(), 1);
                }
                let source =
                    Source::from_xml(&part(&bytes, contract::PART_NAME)).expect("shared source");
                assert!(
                    source.author.rules.is_empty(),
                    "ordinary endnotes must not invent watermarks"
                );
                let inverse = source
                    .page_flows
                    .iter()
                    .find(|flow| flow.part_name == "word/document.xml")
                    .expect("whole body inverse");
                let settings_inverse = source
                    .page_flows
                    .iter()
                    .find(|flow| flow.part_name == "word/settings.xml")
                    .expect("full compatibility subtree inverse");
                let restored_settings = flow::restore(&settings_xml, settings_inverse)
                    .expect("settings inverse")
                    .expect("fresh settings");
                assert!(
                    restored_settings.contains("w:val=\"12\""),
                    "the previous native compatibility mode is restored exactly"
                );
                assert_eq!(inverse.replacements.len(), 1);
                assert_eq!(inverse.replacements[0].path, vec![0]);
                let note_inverse = source
                    .page_flows
                    .iter()
                    .find(|flow| flow.part_name == "word/endnotes.xml")
                    .expect("whole note inverse");
                let original_note = flow::restore(&note_xml, note_inverse)
                    .expect("note inverse")
                    .expect("fresh projected note");
                assert_eq!(
                    native::parse(&original_note)
                        .unwrap()
                        .descendants("br")
                        .len(),
                    breaks
                );
                let original = flow::restore(&xml, inverse)
                    .expect("guarded inverse")
                    .expect("fresh complete body source");
                assert_eq!(section_counts(&original), vec![columns]);
                assert_eq!(
                    native::parse(&original)
                        .expect("restored author")
                        .descendants("p")
                        .len(),
                    1
                );
                assert!(
                    original.contains("Note reference"),
                    "author body text must survive the inverse"
                );
                assert_eq!(
                    flow::signature(&native::parse(&original).expect("author XML")),
                    inverse.original_signature
                );
                if let Ok(directory) = std::env::var("OFFICE_DOCS_ENDNOTE_NATIVE_OUTPUT") {
                    std::fs::create_dir_all(&directory).expect("diagnostic output directory");
                    let id = format!(
                        "endnote-height-{height}-native-breaks-{breaks}-columns-{columns}-writer"
                    );
                    let path = std::path::Path::new(&directory).join(format!("{id}.docx"));
                    std::fs::write(&path, &bytes).expect("native diagnostic DOCX");
                    samples.push(json!({"id":id,"path":path,"diagnosticOnly":true,
                        "nativeWriter":true,"noteKind":"endnote","paperHeight":height,
                        "breaks":breaks,"columnCount":columns,"expectedAuthorPhysicalPage":breaks+1,
                        "expectedPhysicalPages":breaks+1,"expectedNoteText":"endnote author"}));
                }
            }
        }
    }
    if let Ok(directory) = std::env::var("OFFICE_DOCS_ENDNOTE_NATIVE_OUTPUT") {
        for columns in [2, 3] {
            let mut input = fixture(columns, 400, 1);
            input["endnotes"]["note"]["content"]["blocks"][1] =
                paragraph("author", "endnote author ABCDEFGH");
            let bytes = export(&input);
            let id = format!("fullwidth-endnote-author-line-columns-{columns}-writer");
            let path = std::path::Path::new(&directory).join(format!("{id}.docx"));
            std::fs::write(&path, &bytes).expect("native line-width diagnostic DOCX");
            samples.push(json!({"id":id,"path":path,"diagnosticOnly":true,
                "nativeWriter":true,"noteKind":"endnote","paperHeight":400,
                "breaks":1,"columnCount":columns,"expectedAuthorPhysicalPage":2,
                "expectedNoteText":"endnote author ABCDEFGH","expectedAuthorLineCount":1}));
        }
        std::fs::write(
            std::path::Path::new(&directory).join("manifest.json"),
            serde_json::to_vec_pretty(&json!({"diagnosticOnly":true,"nativeWriter":true,
                "cases":samples}))
            .expect("native diagnostic manifest"),
        )
        .expect("native diagnostic manifest output");
    }
}

#[test]
fn endnote_page_carriers_do_not_move_content_or_assume_a_missing_body_page() {
    let original = fixture(2, 200, 2);
    let mut with_separator = original.clone();
    with_separator["noteSettings"]["endnote"]["separator"]["blocks"] =
        json!([paragraph("separator", "Author separator")]);
    let mut with_intervening_text = original.clone();
    with_intervening_text["endnotes"]["note"]["content"]["blocks"]
        .as_array_mut()
        .unwrap()
        .insert(1, paragraph("between", "Intervening note text"));
    let mut with_automatic_advance = original;
    let first = &mut with_automatic_advance["officeDocumentNoteBreakProjections"][0];
    first["beforeTop"] = json!(50.005);
    first["availableHeight"] = json!(99.99);
    for (input, content) in [
        (with_separator, Some("Author separator")),
        (with_intervening_text, Some("Intervening note text")),
        (with_automatic_advance, None),
    ] {
        let bytes = export(&input);
        let body = part(&bytes, "word/document.xml");
        assert!(body.contains("w:val=\"continuous\"") && !body.contains("w:pageBreakBefore"));
        let note_xml = part(&bytes, "word/endnotes.xml");
        assert_eq!(native::parse(&note_xml).unwrap().descendants("br").len(), 2);
        if let Some(content) = content {
            assert!(note_xml.contains(content));
        }
    }
}

#[test]
fn endnotes_keep_each_authored_section_and_its_suppressed_owner() {
    let mut input = fixture(2, 400, 0);
    input["noteSettings"]["endnote"]["position"] = json!("sectEnd");
    input["blocks"]
        .as_array_mut()
        .expect("body blocks")
        .extend([
            json!({"id":"second","type":"sectionBreak","runs":[],
            "sectionBreak":{"type":"nextPage","setup":{"columnCount":3,"columnGap":48}}}),
            paragraph("second-body", "Following author body"),
            json!({"id":"third","type":"sectionBreak","runs":[],
            "sectionBreak":{"type":"continuous","setup":{"columnCount":1}}}),
            paragraph("third-body", "Final author body"),
        ]);
    for suppressed in [false, true] {
        input["sectionSetup"]["suppressEndnotes"] = json!(suppressed);
        let geometry = section_geometry::Plan::new(&input).expect("shared destination geometry");
        let destination = if suppressed { 1 } else { 0 };
        assert_eq!(
            geometry.endnote_destination_sections(&input),
            BTreeSet::from([destination])
        );
        let bytes = export(&input);
        let xml = part(&bytes, "word/document.xml");
        assert_eq!(section_counts(&xml), vec![2, 3, 1]);
        let physical = native::parse(&xml).expect("native section columns");
        let physical_sections = physical.descendants("sectPr");
        let start_types = physical_sections
            .iter()
            .map(|section| {
                section
                    .children
                    .iter()
                    .find(|node| node.is(WORD_NS, "type"))
                    .and_then(|node| node.attribute_ns(WORD_NS, "val"))
            })
            .collect::<Vec<_>>();
        assert_eq!(
            start_types,
            vec![None, Some("nextPage"), Some("continuous")]
        );
        let source = Source::from_xml(&part(&bytes, contract::PART_NAME)).expect("shared source");
        let inverse = source
            .page_flows
            .iter()
            .find(|flow| flow.part_name == "word/document.xml")
            .expect("body inverse");
        let original = flow::restore(&xml, inverse)
            .expect("guarded inverse")
            .expect("fresh author");
        let original_root = native::parse(&original).expect("original native sections");
        let author_sections = original_root.descendants("sectPr");
        let author_suppression = author_sections[0]
            .children
            .iter()
            .find(|node| node.is(WORD_NS, "noEndnote"))
            .expect("native author suppression property");
        assert_eq!(
            author_suppression.attribute_ns(WORD_NS, "val"),
            if suppressed { None } else { Some("0") },
            "standard noEndnote preserves the exact authored suppression value"
        );
        assert_eq!(section_counts(&original), vec![2, 3, 1]);
        for text in [
            "Note reference",
            "Following author body",
            "Final author body",
        ] {
            assert!(
                original.contains(text),
                "every author section must remain intact: {text}"
            );
        }
        record_native_section_case(
            if suppressed {
                "section-endnotes-suppressed-owner-writer"
            } else {
                "section-endnotes-first-owner-writer"
            },
            &bytes,
            json!({"expectedAuthorPhysicalPage":if suppressed { 2 } else { 1 },
                "expectedPhysicalPages":2,"expectedBodyTextPages":{
                    "Note reference":1,"Following author body":2,"Final author body":2}}),
        );
    }
}

#[test]
fn terminal_native_table_stays_in_authored_columns_and_carrier_is_owned_by_body_inverse() {
    let mut input = fixture(2, 400, 1);
    input["blocks"]
        .as_array_mut()
        .expect("body blocks")
        .push(json!({"id":"tail-table",
        "type":"table","metadata":{"table":{"id":"tail-grid","columnWidths":[40,40],
            "rows":[{"id":"tail-row","cells":[{"id":"tail-cell","blocks":[
                paragraph("tail-cell-body","Author table")]}, {"id":"tail-cell-two","blocks":[
                paragraph("tail-cell-body-two","Second author cell")]}]}]}}}));
    let bytes = export(&input);
    let xml = part(&bytes, "word/document.xml");
    assert_eq!(section_counts(&xml), vec![2, 1]);
    let source = Source::from_xml(&part(&bytes, contract::PART_NAME)).expect("shared source");
    let inverse = source
        .page_flows
        .iter()
        .find(|flow| flow.part_name == "word/document.xml")
        .expect("complete table/body inverse");
    assert_eq!(inverse.replacements.len(), 1);
    let original = flow::restore(&xml, inverse)
        .expect("guarded inverse")
        .expect("fresh table author");
    let root = native::parse(&original).expect("original native body");
    let body = root
        .children
        .iter()
        .find(|node| node.is(WORD_NS, "body"))
        .expect("author body");
    assert!(
        body.children[body.children.len() - 2].is(WORD_NS, "tbl"),
        "the derived paragraph must not leak into the reopened author body"
    );
    assert_eq!(section_counts(&original), vec![2]);
    record_native_section_case(
        "section-endnotes-terminal-table-writer",
        &bytes,
        json!({"expectedAuthorPhysicalPage":2,"expectedPhysicalPages":2,
            "expectedBodyTextPages":{"Note reference":1,"Author table":1,
                "Second author cell":1}}),
    );
}

#[test]
fn native_endnote_page_break_uses_the_actual_column_proof() {
    let mut input = fixture(2, 400, 1);
    let proof = &mut input["officeDocumentNoteBreakProjections"][0];
    proof["columnWidth"] = json!(116);
    let geometry = section_geometry::Plan::new(&input).expect("endnote destination geometry");
    assert_eq!(
        geometry
            .note_width(&input, super::super::super::NoteKind::Endnote, "note")
            .unwrap(),
        116.0
    );
    assert!(
        geometry.legacy_full_width_endnotes().is_empty(),
        "actual column proof must keep the authored section"
    );
    let bytes = export(&input);
    let body = part(&bytes, "word/document.xml");
    assert_eq!(section_counts(&body), vec![2]);
    let notes = part(&bytes, "word/endnotes.xml");
    assert_eq!(native::parse(&notes).unwrap().descendants("br").len(), 1);
    assert!(
        notes.contains("endnote author"),
        "the authored note and its break must remain native"
    );
}

#[test]
fn complete_endnote_section_inverse_rejects_native_text_columns_and_unproved_content_edits() {
    let bytes = export(&fixture(3, 400, 1));
    let xml = part(&bytes, "word/document.xml");
    let source = Source::from_xml(&part(&bytes, contract::PART_NAME)).expect("shared source");
    let inverse = source
        .page_flows
        .iter()
        .find(|flow| flow.part_name == "word/document.xml")
        .expect("complete body inverse");
    for edited in [
        xml.replace("Note reference", "Current native author"),
        xml.replacen("w:num=\"3\"", "w:num=\"2\"", 1),
        xml.replace("</w:body>", "<!--current native change--></w:body>"),
    ] {
        assert!(
            flow::restore(&edited, inverse)
                .expect("current native XML")
                .is_none(),
            "stale body geometry/content must never replay the original author over native edits"
        );
    }
}

fn settings_plan() -> super::Plan {
    let input = fixture(2, 400, 1);
    let geometry = section_geometry::Plan::new(&input).expect("fullwidth geometry");
    let mut plan = super::Plan::default();
    plan.register(&input, &geometry)
        .expect("endnote destination plan");
    plan
}

#[test]
fn selective_modern_note_settings_preserve_complete_unknown_author_content_and_inverse() {
    let xml = format!(
        "<a:settings xmlns:a=\"{WORD_NS}\" xmlns:x=\"urn:author\" x:root=\"keep\">\
         <a:zoom a:percent=\"90\"/><!--before--><a:compat x:owner=\"author\">\
         <a:useFELayout/><!--author-comment--><?author keep?>\
         <a:compatSetting a:name=\"compatibilityMode\" a:uri=\"{}\" a:val=\"12\" x:flag=\"keep\">\
         <x:policy x:name=\"keep\"/></a:compatSetting><x:future>before<x:item/>after</x:future>\
         </a:compat><a:themeFontLang a:val=\"en-US\"/><!--after--></a:settings>",
        super::OFFICE_WORD
    );
    let original = native::parse(&xml).expect("unknown author settings");
    let mut root = original.clone();
    let mut replacements = Vec::new();
    settings_plan()
        .project_settings(&mut root, &original, &mut replacements)
        .expect("selective compatibility projection");
    assert_eq!(replacements.len(), 1);
    assert_eq!(replacements[0].path, vec![1]);
    let proof = flow::PageFlow {
        part_name: "word/settings.xml".into(),
        original_signature: flow::signature(&original),
        projected_signature: flow::signature(&root),
        replacements,
        derived_links: Vec::new(),
        derived_drawing_ids: Vec::new(),
    };
    let projected = root.render();
    assert_eq!(
        projected.replace("a:val=\"15\"", "a:val=\"12\""),
        original.render(),
        "only the compatibility value may change; all author tokens stay in place"
    );
    let restored = flow::restore(&projected, &proof)
        .expect("complete settings inverse")
        .expect("fresh author settings");
    assert_eq!(
        flow::signature(&native::parse(&restored).expect("author settings")),
        proof.original_signature
    );
    for edited in [
        projected.replace("a:val=\"15\"", "a:val=\"14\""),
        projected.replace("x:flag=\"keep\"", "x:flag=\"native\""),
        projected.replace("author-comment", "current-comment"),
        projected.replace("<?author keep?>", "<?author current?>"),
        projected.replace("x:root=\"keep\"", "x:root=\"native\""),
    ] {
        assert_ne!(
            edited, projected,
            "each stale settings case must edit native content"
        );
        assert!(
            flow::restore(&edited, &proof)
                .expect("valid native settings")
                .is_none(),
            "all settings tokens remain guarded, including unknown author extensions"
        );
    }
}

#[test]
fn modern_note_compatibility_keeps_existing_modern_values_and_rejects_ambiguous_owners() {
    for version in [15, 16] {
        let xml = format!(
            "<w:settings xmlns:w=\"{WORD_NS}\"><w:compat><w:compatSetting \
             w:name=\"compatibilityMode\" w:uri=\"{}\" w:val=\"{version}\"/></w:compat></w:settings>",
            super::OFFICE_WORD
        );
        let original = native::parse(&xml).expect("modern author settings");
        let mut root = original.clone();
        let mut replacements = Vec::new();
        settings_plan()
            .project_settings(&mut root, &original, &mut replacements)
            .expect("modern values stay authoritative");
        assert!(
            replacements.is_empty(),
            "an existing modern mode needs no inverse edit"
        );
        assert_eq!(flow::signature(&root), flow::signature(&original));
    }
    let mode = format!(
        "<w:compatSetting w:name=\"compatibilityMode\" w:uri=\"{}\" w:val=\"12\"/>",
        super::OFFICE_WORD
    );
    for contents in [
        "<w:compat/><w:compat/>".into(),
        format!("<w:compat>{mode}{mode}</w:compat>"),
        format!(
            "<w:compat>{}</w:compat>",
            mode.replace("w:val=\"12\"", "w:val=\"invalid\"")
        ),
    ] {
        let xml = format!("<w:settings xmlns:w=\"{WORD_NS}\">{contents}</w:settings>");
        let original = native::parse(&xml).expect("ambiguous author settings");
        let mut root = original.clone();
        let mut replacements = Vec::new();
        assert!(
            settings_plan()
                .project_settings(&mut root, &original, &mut replacements)
                .is_err(),
            "duplicate and invalid author modes must not be silently overwritten"
        );
        assert_eq!(flow::signature(&root), flow::signature(&original));
    }
}

#[test]
fn selective_note_settings_add_a_guarded_mode_when_missing_and_leave_unrelated_documents_unchanged()
{
    for contents in [
        "<w:themeFontLang w:val=\"en-US\"/>",
        "<w:compat><!--keep--><w:useFELayout/></w:compat><w:themeFontLang w:val=\"en-US\"/>",
    ] {
        let xml = format!("<w:settings xmlns:w=\"{WORD_NS}\">{contents}</w:settings>");
        let original = native::parse(&xml).expect("settings without a mode");
        let mut root = original.clone();
        let mut replacements = Vec::new();
        settings_plan()
            .project_settings(&mut root, &original, &mut replacements)
            .expect("modern mode insertion");
        let proof = flow::PageFlow {
            part_name: "word/settings.xml".into(),
            original_signature: flow::signature(&original),
            projected_signature: flow::signature(&root),
            replacements,
            derived_links: Vec::new(),
            derived_drawing_ids: Vec::new(),
        };
        let restored = flow::restore(&root.render(), &proof)
            .expect("missing mode inverse")
            .expect("fresh native mode insertion");
        assert_eq!(
            flow::signature(&native::parse(&restored).expect("author settings")),
            proof.original_signature
        );
    }
    for columns in [1, 2, 3] {
        let input = json!({"kind":"document","name":"ordinary author document",
            "blocks":[paragraph("body", "Ordinary author body")],
            "sectionSetup":{"columnCount":columns,"columnGap":48}});
        let bytes = export(&input);
        let settings =
            native::parse(&part(&bytes, "word/settings.xml")).expect("ordinary native settings");
        let modes = settings.descendants("compatSetting");
        let mode = modes
            .iter()
            .find(|node| node.attribute_ns(WORD_NS, "name") == Some("compatibilityMode"))
            .expect("existing native default");
        assert_eq!(
            mode.attribute_ns(WORD_NS, "val"),
            Some("12"),
            "unrelated ordinary documents keep their existing compatibility mode"
        );
    }
}
