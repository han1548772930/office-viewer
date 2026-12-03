//! Real ZIP contracts for native page flow, single SDT/note owners and stale
//! binding graphs. Drafts only; physical Word pagination is a separate matrix.
use super::*;
use office_io_common::{
    conditional_format_xml as native, document_content_controls as controls,
    document_custom_xml as opc, document_table_source as table_source,
    document_watermark_page_flow as flow,
};
#[path = "document_watermark_note_decoration_projection_tests.rs"]
mod note_decoration_projection;

fn pages() -> Value {
    model(json!({ "kind":"pages", "startPage":1, "endPage":8 }))
}
fn anchor(block: &str, offset: usize, page: u32, owner: &str) -> Value {
    json!({ "ruleId":"author", "pageIndex":page, "sectionId":"first", "width":400, "height":300,
        "blockId":block, "offset":offset, "owner":owner, "lineTop":42.5 })
}
fn set_anchors(input: &mut Value, anchors: Vec<Value>) {
    input["officeDocumentWatermarkPageAnchors"] =
        json!({ "anchors":anchors, "unprojectedPages":[] });
}
fn plain() -> Value {
    let mut input = pages();
    input["blocks"][0]["runs"] = json!([
        {"text":"A😀","bold":true,"fontFamily":"Arial","fontSize":11},
        {"text":"BC","bold":true,"fontFamily":"Arial","fontSize":11},
        {"text":"DEFG","bold":true,"fontFamily":"Arial","fontSize":11}
    ]);
    input
}
fn baseline(input: &Value) -> Vec<u8> {
    let mut input = input.clone();
    let object = input.as_object_mut().unwrap();
    for key in [
        "watermark",
        "documentWatermark",
        "officeDocumentWatermarkTiles",
        "officeDocumentWatermarkPageAnchors",
    ] {
        object.remove(key);
    }
    export(&input)
}
fn signature(xml: &str) -> String {
    flow::signature(&native::parse(xml).unwrap())
}
fn word_nodes<'a>(node: &'a chart_xml::Node, name: &str) -> Vec<&'a chart_xml::Node> {
    node.descendants(name)
        .into_iter()
        .filter(|node| node.namespace.as_deref() == Some(contract::WORD_NS))
        .collect()
}
fn visible(node: &chart_xml::Node) -> String {
    if node.namespace.as_deref() == Some(contract::WORD_NS) && node.name == "t" {
        return node.text.clone();
    }
    node.children.iter().map(visible).collect()
}
fn source(bytes: &[u8]) -> Source {
    Source::from_xml(&part(bytes, contract::PART_NAME)).unwrap()
}
fn sanitized(bytes: &[u8]) -> Vec<u8> {
    let result = restore(bytes);
    assert!(result.warnings.is_empty(), "{:?}", result.warnings);
    assert_eq!(
        result.watermark.unwrap()["author"]["rules"][0]["id"],
        "author"
    );
    result
        .sanitized_package
        .expect("fresh page projection must be removed")
}
fn full_inverse(bytes: &[u8]) {
    let source = source(bytes);
    assert!(!source.page_flows.is_empty());
    for inverse in &source.page_flows {
        let current = part(bytes, &inverse.part_name);
        assert_eq!(signature(&current), inverse.projected_signature);
        let original = flow::restore(&current, inverse)
            .unwrap()
            .expect("fresh native inverse");
        assert_eq!(
            signature(&original),
            inverse.original_signature,
            "{}",
            inverse.part_name
        );
    }
}
fn compare_parts(left: &[u8], right: &[u8], paths: &[&str]) {
    for path in paths {
        let actual = part(left, path);
        let expected = part(right, path);
        assert_eq!(
            signature(&actual),
            signature(&expected),
            "{path}\nactual native part:\n{actual}\nexpected native part:\n{expected}"
        );
    }
}
fn xml_change(xml: &str) -> String {
    let at = xml
        .rfind("</")
        .expect("fixture root has an explicit closing tag");
    let mut result = xml.to_owned();
    result.insert_str(at, "<!--external source edit-->");
    result
}
fn stale_preserves_native(bytes: &[u8], path: &str, changed: String) {
    let edited = rewrite(
        bytes,
        BTreeMap::from([(path.into(), changed.into_bytes())]),
        None,
    );
    let result = restore(&edited);
    assert_eq!(
        result.watermark.unwrap()["author"]["rules"],
        json!([]),
        "{path}"
    );
    assert!(
        result.sanitized_package.is_none(),
        "stale {path} must not publish even a partial inverse"
    );
    assert!(
        result
            .warnings
            .iter()
            .any(|warning| warning.contains("NATIVE_CHANGED")),
        "{path}"
    );
    for proof in source(bytes).projections {
        let xml = part(&edited, &proof.part_name);
        let root = chart_xml::parse(&xml).unwrap();
        assert!(
            root.descendants("drawing")
                .into_iter()
                .any(|node| contract::drawing_identity(node)
                    == Some((proof.drawing_id.as_str(), proof.relationship_id.as_str()))),
            "stale {path} keeps current native art"
        );
    }
}
fn cell(id: &str, column: usize, text: &str) -> Value {
    let mut block = paragraph(&format!("{id}-p"), text);
    if text == "A😀BCDEFG" {
        block["runs"] = plain()["blocks"][0]["runs"].clone();
    }
    json!({"id":id,"columnIndex":column,"rowSpan":1,"colSpan":1,"style":{},"blocks":[block]})
}
fn table(id: &str, rows: Vec<Value>, widths: Vec<f64>, headers: usize) -> Value {
    json!({"id":id,"type":"table","runs":[],"metadata":{"table":{"columnWidths":widths,
        "headerRowCount":headers,"titleRow":headers>0,"style":{"layout":"fixed"},"rows":rows}}})
}
fn cursor(
    table_id: &str,
    row: u32,
    row_id: &str,
    height: f64,
    paragraphs: Vec<Value>,
    repeat: bool,
) -> Value {
    json!({"tableId":table_id,"row":row,"rowId":row_id,"consumedHeight":height,"repeatHeader":repeat,
        "complete":[],"paragraphs":paragraphs,"tables":[]})
}
fn table_anchor(block: &str, offset: usize, page: u32, cursor: Value) -> Value {
    let mut value = anchor(block, offset, page, "document");
    value["tableContinuation"] = cursor;
    value
}
fn one_table() -> Value {
    let mut input = pages();
    input["blocks"] = json!([table(
        "table",
        vec![json!({"id":"row","cells":[
            cell("left",0,"A😀BCDEFG"), cell("right",1,"A😀BCDEFG")
        ]})],
        vec![80.0, 100.0],
        0
    )]);
    input
}
fn bound(input: &mut Value, placement: &str, kind: &str, block: &str, length: usize) {
    input["customXmlParts"] = json!([{"partName":"customXml/item.xml","xml":"<root><value>A😀BCDEFG</value></root>",
        "storeItemID":"{12345678-1234-1234-1234-123456789abc}"}]);
    input["contentControls"] = json!([{"id":"bound","type":kind,"placement":placement,"blockId":block,
        "startOffset":0,"endOffset":length,"lock":"sdtContentLocked","alias":"Single owner",
        "dataBinding":{"xpath":"/root/value","storeItemID":"{12345678-1234-1234-1234-123456789abc}"}}]);
}

#[test]
fn ordinary_continuation_accepts_real_utf16_boundary_and_rejects_surrogate_interiors() {
    let mut input = plain();
    set_anchors(&mut input, vec![anchor("body", 3, 1, "document")]);
    let bytes = export(&input);
    full_inverse(&bytes);
    let current = chart_xml::parse(&part(&bytes, "word/document.xml")).unwrap();
    assert!(
        word_nodes(&current, "pageBreakBefore")
            .iter()
            .any(|node| node.attribute_ns(contract::WORD_NS, "val") == Some("1"))
    );
    assert_eq!(
        visible(&current),
        visible(&chart_xml::parse(&part(&baseline(&input), "word/document.xml")).unwrap())
    );
    compare_parts(
        &sanitized(&bytes),
        &baseline(&input),
        &["word/document.xml", "word/styles.xml"],
    );
    input["officeDocumentWatermarkPageAnchors"]["anchors"][0]["offset"] = json!(2);
    assert!(office_writer::export_docx_bytes(&input.to_string()).is_err());
}

#[test]
fn heading_and_list_continuations_preserve_first_owner_and_remove_all_derived_properties_on_reopen()
{
    for kind in ["heading", "listItem"] {
        let mut input = plain();
        input["blocks"][0]["type"] = json!(kind);
        input["blocks"][0]["level"] = json!(2);
        input["blocks"][0]["ordered"] = json!(true);
        input["blocks"][0]["metadata"]["list"] = json!({"type":"ordered","level":0,"start":1});
        set_anchors(
            &mut input,
            vec![
                anchor("body", 3, 1, "document"),
                anchor("body", 5, 2, "document"),
            ],
        );
        let bytes = export(&input);
        full_inverse(&bytes);
        assert!(part(&bytes, "word/styles.xml").contains("OfficeStudioWatermarkContinuation"));
        let clean = sanitized(&bytes);
        assert!(!part(&clean, "word/styles.xml").contains("OfficeStudioWatermarkContinuation"));
        compare_parts(
            &clean,
            &baseline(&input),
            &["word/document.xml", "word/styles.xml"],
        );
    }
}

#[test]
fn hyperlinks_bookmarks_fields_and_unbound_inline_controls_keep_their_event_order_through_full_native_inverse()
 {
    let mut input = plain();
    input["blocks"][0]["runs"][1]["href"] = json!("https://example.test/current");
    input["metadata"]["officeBookmarks"] = json!({"version":1,"bookmarks":[{"id":"bookmark","name":"source","start":{"blockId":"body","offset":3},
        "end":{"blockId":"body","offset":9}}]});
    input["blocks"][0]["metadata"]["documentTextFields"] = json!({"version":1,"fields":[
        {"id":"date","field":"DATE","instruction":" DATE ","cachedResult":"BCDEFG","startOffset":3,"endOffset":9,"locked":true}
    ]});
    input["contentControls"] = json!([{"id":"text-control","type":"richText","blockId":"body","startOffset":3,"endOffset":9,
        "alias":"Original text","placement":"inline"}]);
    set_anchors(&mut input, vec![anchor("body", 5, 1, "document")]);
    let bytes = export(&input);
    full_inverse(&bytes);
    let clean = sanitized(&bytes);
    compare_parts(
        &clean,
        &baseline(&input),
        &["word/document.xml", "word/styles.xml"],
    );
    let root = chart_xml::parse(&part(&clean, "word/document.xml")).unwrap();
    assert_eq!(word_nodes(&root, "fldChar").len(), 3);
    assert!(
        word_nodes(&root, "fldChar")
            .iter()
            .any(|node| node.attribute_ns(contract::WORD_NS, "fldLock") == Some("1"))
    );
    assert!(
        word_nodes(&root, "hyperlink")
            .iter()
            .any(|node| node.attribute_ns(contract::REL_NS, "id").is_some())
    );
    assert!(
        word_nodes(&root, "bookmarkStart")
            .iter()
            .any(|node| node.attribute_ns(contract::WORD_NS, "name") == Some("source"))
    );
    assert_eq!(word_nodes(&root, "sdt").len(), 1);
}

#[test]
fn bound_inline_and_block_plaintext_controls_keep_one_cache_run_one_native_id_and_binding() {
    for placement in ["inline", "block"] {
        let mut input = plain();
        bound(&mut input, placement, "text", "body", 9);
        set_anchors(
            &mut input,
            vec![
                anchor("body", 3, 1, "document"),
                anchor("body", 5, 2, "document"),
            ],
        );
        let bytes = export(&input);
        full_inverse(&bytes);
        let root = chart_xml::parse(&part(&bytes, "word/document.xml")).unwrap();
        let sdts = word_nodes(&root, "sdt");
        assert_eq!(sdts.len(), 1);
        assert_eq!(word_nodes(sdts[0], "id").len(), 1);
        assert_eq!(word_nodes(sdts[0], "dataBinding").len(), 1);
        assert_eq!(
            word_nodes(sdts[0], "r").len(),
            1,
            "{placement} plain-text cache must remain a single native run"
        );
        assert_eq!(visible(sdts[0]), "A😀BCDEFG");
        assert!(word_nodes(sdts[0],"lock").iter().any(|node| node.attribute_ns(contract::WORD_NS,"val") == Some("sdtContentLocked")));
        assert_eq!(word_nodes(&root, "lastRenderedPageBreak").len(), 2);
        assert!(
            !word_nodes(&root, "pageBreakBefore")
                .iter()
                .any(|node| node.attribute_ns(contract::WORD_NS, "val") == Some("1"))
        );
        for drawing in word_nodes(&root, "drawing") {
            let position = drawing.descendants("positionV");
            assert_eq!(position[0].attribute_ns("", "relativeFrom"), Some("line"));
            assert_eq!(
                position[0].descendants("posOffset")[0].text,
                (-(42.5 * 9525.0_f64).round()).to_string()
            );
        }
        let clean = sanitized(&bytes);
        let clean_root = chart_xml::parse(&part(&clean, "word/document.xml")).unwrap();
        assert_eq!(word_nodes(&clean_root, "sdt").len(), 1);
        assert_eq!(word_nodes(&clean_root, "dataBinding").len(), 1);
        assert_eq!(visible(word_nodes(&clean_root, "sdt")[0]), "A😀BCDEFG");
        assert!(word_nodes(&clean_root, "drawing").is_empty());
        assert!(word_nodes(&clean_root, "lastRenderedPageBreak").is_empty());
    }
}

#[test]
fn zero_offset_bound_plaintext_is_single_run_without_manufacturing_a_page_flow_patch() {
    let mut input = plain();
    bound(&mut input, "block", "text", "body", 9);
    set_anchors(&mut input, vec![anchor("body", 0, 0, "document")]);
    let bytes = export(&input);
    assert!(source(&bytes).page_flows.is_empty());
    let root = chart_xml::parse(&part(&bytes, "word/document.xml")).unwrap();
    assert_eq!(word_nodes(word_nodes(&root, "sdt")[0], "r").len(), 1);
    assert!(!source(&bytes).page_flow_dependencies.is_empty());
    assert!(
        word_nodes(
            &chart_xml::parse(&part(&sanitized(&bytes), "word/document.xml")).unwrap(),
            "drawing"
        )
        .is_empty()
    );
}

#[test]
fn atomic_and_repeating_controls_never_clone_the_native_owner_for_page_continuations() {
    for kind in [
        "date",
        "dropDownList",
        "checkbox",
        "repeatingSection",
        "repeatingSectionItem",
    ] {
        let mut input = plain();
        input["contentControls"] = json!([{"id":"single","type":kind,"placement":"inline","blockId":"body",
            "startOffset":0,"endOffset":9,"alias":"Original","lock":"sdtContentLocked"}]);
        set_anchors(&mut input, vec![anchor("body", 3, 1, "document")]);
        let bytes = export(&input);
        full_inverse(&bytes);
        let root = chart_xml::parse(&part(&bytes, "word/document.xml")).unwrap();
        assert_eq!(word_nodes(&root, "sdt").len(), 1, "{kind}");
        assert_eq!(word_nodes(&root, "id").len(), 1, "{kind}");
        assert!(
            word_nodes(&root, "pageBreakBefore")
                .iter()
                .all(|node| node.attribute_ns(contract::WORD_NS, "val") != Some("1"))
        );
        let clean = sanitized(&bytes);
        compare_parts(&clean, &baseline(&input), &["word/document.xml"]);
    }
}

#[test]
fn table_multi_cell_and_same_row_multi_cut_inverse_reproduces_the_complete_table_and_styles() {
    let mut input = one_table();
    let mut anchors = Vec::new();
    for (page, offset, height) in [(1, 3, 20.0), (2, 5, 40.0)] {
        let continuation = cursor(
            "table",
            0,
            "row",
            height,
            vec![
                json!({"blockId":"left-p","offset":offset}),
                json!({"blockId":"right-p","offset":offset}),
            ],
            false,
        );
        anchors.push(table_anchor("left-p", offset, page, continuation));
    }
    set_anchors(&mut input, anchors);
    let bytes = export(&input);
    full_inverse(&bytes);
    let root = chart_xml::parse(&part(&bytes, "word/document.xml")).unwrap();
    assert_eq!(word_nodes(&root, "tbl").len(), 3);
    compare_parts(
        &sanitized(&bytes),
        &baseline(&input),
        &[
            "word/document.xml",
            "word/styles.xml",
            table_source::TABLE_SOURCE_PART,
        ],
    );
}

#[test]
fn retained_table_mixes_complete_cursor_and_independent_paragraph_markers_without_losing_any_carrier()
 {
    let mut input = one_table();
    let continuation = cursor(
        "table",
        0,
        "row",
        20.0,
        vec![
            json!({"blockId":"left-p","offset":3}),
            json!({"blockId":"right-p","offset":3}),
        ],
        false,
    );
    set_anchors(
        &mut input,
        vec![
            table_anchor("left-p", 3, 1, continuation),
            anchor("right-p", 5, 2, "document"),
        ],
    );
    let bytes = export(&input);
    full_inverse(&bytes);
    let root = chart_xml::parse(&part(&bytes, "word/document.xml")).unwrap();
    assert_eq!(word_nodes(&root, "tbl").len(), 1);
    assert_eq!(word_nodes(&root, "drawing").len(), 2);
    assert!(
        root.descendants("positionV")
            .iter()
            .all(|node| node.attribute_ns("", "relativeFrom") == Some("line"))
    );
    compare_parts(
        &sanitized(&bytes),
        &baseline(&input),
        &["word/document.xml"],
    );
}

#[test]
fn native_cell_and_row_bound_controls_keep_the_physical_tc_tr_vmerge_and_unique_registry() {
    for placement in ["cell", "row"] {
        let mut input = one_table();
        bound(&mut input, "block", "richText", "left-p", 9);
        if placement == "cell" {
            input["contentControls"][0]["blockRange"] = json!({"blockIds":["left-p"]});
            input["contentControls"][0]["metadata"] = json!({"nativeTableCellControl":true});
        } else {
            input["contentControls"][0]["placement"] = json!("row");
            input["contentControls"][0]["blockId"] = json!("left-p");
            input["contentControls"][0]["startOffset"] = json!(0);
            input["contentControls"][0]["endOffset"] = json!(0);
            input["contentControls"][0]["tableRowRange"] =
                json!({"tableId":"table","rowIds":["row"]});
        }
        let continuation = cursor(
            "table",
            0,
            "row",
            20.0,
            vec![
                json!({"blockId":"left-p","offset":3}),
                json!({"blockId":"right-p","offset":3}),
            ],
            false,
        );
        set_anchors(&mut input, vec![table_anchor("left-p", 3, 1, continuation)]);
        let bytes = export(&input);
        full_inverse(&bytes);
        let root = chart_xml::parse(&part(&bytes, "word/document.xml")).unwrap();
        assert_eq!(word_nodes(&root, "tbl").len(), 1);
        assert_eq!(word_nodes(&root, "tr").len(), 1);
        assert_eq!(word_nodes(&root, "tc").len(), 2);
        assert_eq!(word_nodes(&root, "sdt").len(), 1);
        assert_eq!(word_nodes(&root, "dataBinding").len(), 1);
        compare_parts(
            &sanitized(&bytes),
            &baseline(&input),
            &[
                "word/document.xml",
                controls::CONTROL_SOURCE_PART,
                table_source::TABLE_SOURCE_PART,
            ],
        );
    }
}

#[test]
fn nested_table_cursor_cuts_the_original_outer_owner_instead_of_creating_an_independent_table_flow()
{
    let mut input = one_table();
    let inner = table(
        "inner",
        vec![json!({"id":"inner-row","cells":[cell("nested",0,"A😀BCDEFG")]})],
        vec![60.0],
        0,
    );
    input["blocks"][0]["metadata"]["table"]["rows"][0]["cells"][0]["blocks"]
        .as_array_mut()
        .unwrap()
        .push(inner);
    let mut outer = cursor(
        "table",
        0,
        "row",
        30.0,
        vec![json!({"blockId":"right-p","offset":3})],
        false,
    );
    outer["complete"] = json!(["left-p"]);
    outer["tables"] = json!([cursor(
        "inner",
        0,
        "inner-row",
        20.0,
        vec![json!({"blockId":"nested-p","offset":3})],
        false
    )]);
    set_anchors(&mut input, vec![table_anchor("nested-p", 3, 1, outer)]);
    let bytes = export(&input);
    full_inverse(&bytes);
    assert_eq!(
        source(&bytes)
            .page_flows
            .iter()
            .filter(|flow| flow.part_name == "word/document.xml")
            .count(),
        1
    );
    compare_parts(
        &sanitized(&bytes),
        &baseline(&input),
        &[
            "word/document.xml",
            "word/styles.xml",
            table_source::TABLE_SOURCE_PART,
        ],
    );
}

#[test]
fn repeated_header_extends_only_the_real_vmerge_header_range_and_does_not_clone_bound_header_controls()
 {
    for repeat in [false, true] {
        let mut input = pages();
        let mut header = cell("header", 0, "Header");
        header["rowSpan"] = json!(2);
        input["blocks"] = json!([table(
            "table",
            vec![
                json!({"id":"head","cells":[header]}),
                json!({"id":"covered","cells":[]}),
                json!({"id":"body-row","cells":[cell("body-cell",0,"A😀BCDEFG")]})
            ],
            vec![180.0],
            1
        )]);
        bound(&mut input, "inline", "text", "header-p", 6);
        let continuation = cursor(
            "table",
            2,
            "body-row",
            20.0,
            vec![json!({"blockId":"body-cell-p","offset":3})],
            repeat,
        );
        set_anchors(
            &mut input,
            vec![table_anchor("body-cell-p", 3, 1, continuation)],
        );
        let bytes = export(&input);
        full_inverse(&bytes);
        let root = chart_xml::parse(&part(&bytes, "word/document.xml")).unwrap();
        assert_eq!(word_nodes(&root, "tbl").len(), 1);
        assert_eq!(word_nodes(&root, "sdt").len(), 1);
        assert_eq!(word_nodes(&root, "vMerge").len(), 2);
        let headers = word_nodes(&root, "tblHeader")
            .iter()
            .filter(|node| node.attribute_ns(contract::WORD_NS, "val") != Some("0"))
            .count();
        assert_eq!(headers, if repeat { 2 } else { 1 });
        compare_parts(
            &sanitized(&bytes),
            &baseline(&input),
            &["word/document.xml", table_source::TABLE_SOURCE_PART],
        );
    }
}

#[test]
fn malformed_or_foreign_table_cursors_and_unmeasured_single_owner_lines_fail_before_output() {
    let mut input = one_table();
    let current = cursor(
        "table",
        0,
        "row",
        20.0,
        vec![json!({"blockId":"left-p","offset":3})],
        false,
    );
    set_anchors(
        &mut input,
        vec![table_anchor("left-p", 3, 1, current.clone())],
    );
    for (key, value) in [
        ("rowId", json!("different-row")),
        ("tableId", json!("missing-table")),
        ("row", json!(9)),
        (
            "paragraphs",
            json!([{"blockId":"foreign-paragraph","offset":3}]),
        ),
    ] {
        let mut invalid = input.clone();
        invalid["officeDocumentWatermarkPageAnchors"]["anchors"][0]["tableContinuation"][key] =
            value;
        assert!(
            office_writer::export_docx_bytes(&invalid.to_string()).is_err(),
            "{key}"
        );
    }
    let mut invalid = plain();
    bound(&mut invalid, "inline", "text", "body", 9);
    let mut position = anchor("body", 3, 1, "document");
    position.as_object_mut().unwrap().remove("lineTop");
    set_anchors(&mut invalid, vec![position]);
    assert!(office_writer::export_docx_bytes(&invalid.to_string()).is_err());
}

#[test]
fn footnote_and_endnote_continuations_keep_one_native_note_reference_and_original_story() {
    for (collection, kind, native_name) in [
        ("footnotes", "footnote", "footnote"),
        ("endnotes", "endnote", "endnote"),
    ] {
        let mut input = plain();
        input["blocks"][0]["runs"].as_array_mut().unwrap().push(
            json!({"id":"reference","text":"1","metadata":{"note":{"type":kind,"noteId":"note"}}}),
        );
        let mut note = paragraph("note-p", "A😀BCDEFG");
        note["runs"] = plain()["blocks"][0]["runs"].clone();
        input[collection] = json!({"note":{"id":"note","referenceBlockId":"body","referenceRunId":"reference","content":{"blocks":[note]}}});
        input["noteSettings"] = json!({"footnote":{},"endnote":{}});
        set_anchors(
            &mut input,
            vec![
                anchor("note-p", 3, 1, collection),
                anchor("note-p", 5, 2, collection),
            ],
        );
        let bytes = export(&input);
        full_inverse(&bytes);
        let path = format!("word/{collection}.xml");
        let root = chart_xml::parse(&part(&bytes, &path)).unwrap();
        let notes = word_nodes(&root, native_name)
            .into_iter()
            .filter(|node| !matches!(node.attribute_ns(contract::WORD_NS, "id"), Some("-1" | "0")))
            .collect::<Vec<_>>();
        assert_eq!(notes.len(), 1);
        assert_eq!(word_nodes(notes[0], "p").len(), 1);
        assert_eq!(word_nodes(notes[0], "drawing").len(), 2);
        assert!(
            word_nodes(notes[0], "pageBreakBefore")
                .iter()
                .all(|node| node.attribute_ns(contract::WORD_NS, "val") != Some("1"))
        );
        let body = chart_xml::parse(&part(&bytes, "word/document.xml")).unwrap();
        assert_eq!(word_nodes(&body, &format!("{kind}Reference")).len(), 1);
        compare_parts(
            &sanitized(&bytes),
            &baseline(&input),
            &["word/document.xml", &path],
        );
    }
}

#[test]
fn odd_even_blank_section_inverse_removes_derived_stories_and_restores_logical_restart() {
    for kind in ["oddPage", "evenPage"] {
        for following in [1, 3] {
            let mut input = pages();
            input["blocks"][1]["sectionBreak"]["type"] = json!(kind);
            input["officeDocumentWatermarkPageAnchors"] = json!({"anchors":[],"unprojectedPages":[],"blankPages":[{
                "ruleId":"author","pageIndex":1,"sectionId":"second","width":400,"height":300,"pageNumber":2,"followingPageNumber":following
            }]});
            let bytes = export(&input);
            full_inverse(&bytes);
            let proof = source(&bytes);
            let links = &proof
                .page_flows
                .iter()
                .find(|flow| flow.part_name == "word/document.xml")
                .unwrap()
                .derived_links;
            assert_eq!(links.len(), 2);
            let clean = sanitized(&bytes);
            let refs = part(&clean, "word/_rels/document.xml.rels");
            for link in links {
                assert!(!refs.contains(&link.relationship_id));
            }
            compare_parts(&clean, &baseline(&input), &["word/document.xml"]);
            for link in links {
                stale_preserves_native(
                    &bytes,
                    &link.part_name,
                    xml_change(&part(&bytes, &link.part_name)),
                );
            }
        }
    }
}

#[test]
fn fresh_physical_scopes_guard_styles_settings_table_registry_and_control_registry_without_partial_inverse()
 {
    let mut input = one_table();
    input["contentControls"] =
        json!([{"id":"text","type":"richText","blockId":"left-p","startOffset":0,"endOffset":9}]);
    let continuation = cursor(
        "table",
        0,
        "row",
        20.0,
        vec![
            json!({"blockId":"left-p","offset":3}),
            json!({"blockId":"right-p","offset":3}),
        ],
        false,
    );
    set_anchors(&mut input, vec![table_anchor("left-p", 3, 1, continuation)]);
    let bytes = export(&input);
    full_inverse(&bytes);
    let source = source(&bytes);
    for path in [
        "word/document.xml",
        "word/styles.xml",
        "word/settings.xml",
        table_source::TABLE_SOURCE_PART,
        controls::CONTROL_SOURCE_PART,
    ] {
        assert!(
            source.page_flows.iter().any(|flow| flow.part_name == path)
                || source.page_flow_dependencies.contains_key(path)
                || source.physical_layout_sources.contains_key(path),
            "{path} is a real freshness dependency"
        );
        stale_preserves_native(&bytes, path, xml_change(&part(&bytes, path)));
    }
    let owner = &source.projections[0].part_name;
    let relations = opc::relationship_part(owner);
    stale_preserves_native(
        &bytes,
        &relations,
        part(&bytes, &relations).replace("officeDocumentWatermark1.png", "missing-watermark.png"),
    );
}

#[test]
fn actual_bound_xml_data_props_relationships_and_content_types_guard_zero_patch_physical_scopes() {
    let mut input = plain();
    bound(&mut input, "inline", "text", "body", 9);
    set_anchors(&mut input, vec![anchor("tail", 0, 0, "document")]);
    let bytes = export(&input);
    let source = source(&bytes);
    assert!(source.page_flows.is_empty());
    let dependencies = &source.page_flow_dependencies;
    assert!(dependencies.contains_key("customXml/item.xml"));
    assert!(dependencies.contains_key("customXml/_rels/item.xml.rels"));
    assert!(dependencies.contains_key("word/_rels/document.xml.rels"));
    assert!(dependencies.contains_key("[Content_Types].xml"));
    let properties = dependencies
        .keys()
        .find(|path| part(&bytes, path).contains("datastoreItem"))
        .unwrap();
    for path in [
        "customXml/item.xml",
        "customXml/_rels/item.xml.rels",
        properties,
        "word/_rels/document.xml.rels",
        "[Content_Types].xml",
    ] {
        stale_preserves_native(&bytes, path, xml_change(&part(&bytes, path)));
    }
    assert!(restore(&bytes).warnings.is_empty());
}

#[test]
fn multiple_live_bound_stores_exceed_the_old_eight_dependency_cap_without_omitting_any_native_owner()
 {
    let mut input = pages();
    input["blocks"][0]["runs"] = json!([{"text":"oldoldold"}]);
    let mut parts = Vec::new();
    let mut controls = Vec::new();
    for index in 0..3 {
        let store = format!("{{12345678-1234-1234-1234-{index:012}}}");
        parts.push(json!({"partName":format!("customXml/data{index}.xml"),"xml":"<root><value>old</value></root>","storeItemID":store}));
        controls.push(json!({"id":format!("bound{index}"),"type":"text","placement":"inline","blockId":"body","startOffset":index*3,"endOffset":index*3+3,
            "dataBinding":{"xpath":"/root/value","storeItemID":store}}));
    }
    input["customXmlParts"] = json!(parts);
    input["contentControls"] = json!(controls);
    set_anchors(&mut input, vec![anchor("tail", 0, 0, "document")]);
    let bytes = export(&input);
    let source = source(&bytes);
    assert!(source.page_flow_dependencies.len() > 8);
    assert!(source.page_flow_dependencies.len() <= flow::MAX_FLOW_DEPENDENCIES);
    for index in 0..3 {
        assert!(
            source
                .page_flow_dependencies
                .contains_key(&format!("customXml/data{index}.xml"))
        );
    }
    let clean = sanitized(&bytes);
    compare_parts(&clean, &baseline(&input), &["word/document.xml"]);
}

#[path = "document_watermark_empty_page_tests.rs"]
mod empty_page_tests;
#[path = "document_watermark_textless_table_tests.rs"]
mod textless_table_tests;
#[path = "document_watermark_note_break_projection_tests.rs"]
mod note_break_projection_tests;
