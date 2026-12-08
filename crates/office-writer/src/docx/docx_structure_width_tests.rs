//! Deferred actual-host geometry and responsive native projection contracts.
use std::io::{Cursor, Read};

use office_io_common::conditional_format_xml;
use office_io_common::document_watermark::WORD_NS;
use serde_json::{Value, json};

use super::{layout, prepare};

fn paragraph(id: &str) -> Value {
    json!({"id":id,"type":"paragraph","level":0,"runs":[{"text":id}],"style":{},"metadata":{}})
}
fn quote(id: &str) -> Value {
    json!({"id":id,"type":"quote","level":0,"runs":[],"style":{},"metadata":{},"children":[paragraph(&format!("{id}-p"))]})
}
fn model(blocks: Vec<Value>) -> Value {
    json!({"kind":"document","blocks":blocks,"page":{"width":800,"height":1000,"marginLeft":50,"marginRight":50,"marginTop":40,"marginBottom":40}})
}
fn table(block: &Value) -> &Value {
    &block["metadata"]["table"]
}
fn width(block: &Value) -> f64 {
    table(block)["columnWidths"]
        .as_array()
        .unwrap()
        .iter()
        .map(|value| value.as_f64().unwrap())
        .sum()
}
fn close(left: f64, right: f64) {
    assert!((left - right).abs() < 1.0 / 14.0, "{left} != {right}");
}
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
fn group(case: &Value, id: &str) -> Value {
    let columns=case["ratios"].as_array().unwrap().iter().enumerate().map(|(index,ratio)|json!({"id":format!("{id}-c{index}"),"widthRatio":ratio,"minWidth":case["minimums"][index],"blocks":[quote(&format!("{id}-q{index}"))]})).collect::<Vec<_>>();
    json!({"id":id,"type":"columns","level":0,"runs":[],"style":{},"metadata":{},"columns":{"version":1,"gap":case["gap"],"layout":"fixed","responsive":case["responsive"],"horizontalPadding":8,"minHeight":72,"columns":columns}})
}

#[test]
fn fixed_shared_cases_match_canvas_minimum_allocation_and_responsive_thresholds() {
    let cases: Vec<Value> = serde_json::from_str(include_str!(
        "../../../../tests/fixtures/docs/column-layout-cases.json"
    ))
    .unwrap();
    for case in cases {
        let block = group(&case, "group");
        let result =
            layout::column_layout(&block["columns"], case["available"].as_f64().unwrap()).unwrap();
        assert_eq!(
            result.stacked,
            case["stacked"].as_bool().unwrap(),
            "{}",
            case["id"]
        );
        assert_eq!(result.gap, case["gap"].as_f64().unwrap());
        for (actual, expected) in result.widths.iter().zip(case["widths"].as_array().unwrap()) {
            close(*actual, expected.as_f64().unwrap());
        }
    }
}

#[test]
fn body_structures_follow_each_real_section_and_native_sectpr_uses_the_same_geometry() {
    let mut input = model(vec![
        quote("first"),
        json!({"id":"next","type":"sectionBreak","sectionBreak":{"type":"nextPage","setup":{"width":600,"marginLeft":0,"marginRight":0}},"runs":[]}),
        quote("second"),
    ]);
    input["sectionSetup"] = json!({"columnCount":2,"columnGap":20,"columnSeparator":"line"});
    let projected = prepare(input.clone()).unwrap();
    close(width(&projected["blocks"][0]), 340.0);
    close(width(&projected["blocks"][2]), 600.0);
    let bytes = crate::export_docx_bytes(&input.to_string()).unwrap().0;
    let xml = part(&bytes, "word/document.xml");
    for text in [
        "w:w=\"12000\"",
        "w:w=\"9000\"",
        "w:left=\"0\"",
        "w:num=\"2\"",
        "w:space=\"300\"",
        "w:sep=\"1\"",
    ] {
        assert!(xml.contains(text), "{text}");
    }
}

#[test]
fn header_footer_hosts_use_full_section_width_while_body_uses_its_own_text_column() {
    let mut input = model(vec![
        quote("body"),
        json!({"id":"next","type":"sectionBreak","sectionBreak":{"type":"nextPage","setup":{"width":600}},"runs":[]}),
        quote("next-body"),
    ]);
    input["sectionSetup"] = json!({"columnCount":2,"columnGap":20});
    input["sectionHeaderFooters"] = json!({"first":{"storyContent":{"header":{"blocks":[quote("header")]}}},"next":{"linkToPrevious":false,"storyContent":{"footer":{"blocks":[quote("footer")]}}}});
    let projected = prepare(input).unwrap();
    close(width(&projected["blocks"][0]), 340.0);
    close(
        width(&projected["sectionHeaderFooters"]["first"]["storyContent"]["header"]["blocks"][0]),
        700.0,
    );
    close(
        width(&projected["sectionHeaderFooters"]["next"]["storyContent"]["footer"]["blocks"][0]),
        500.0,
    );
}

#[test]
fn one_native_linked_story_uses_the_narrowest_real_consumer_without_duplicate_controls() {
    let mut input = model(vec![
        paragraph("body"),
        json!({"id":"next","type":"sectionBreak","sectionBreak":{"type":"nextPage","setup":{"width":500}},"runs":[]}),
        paragraph("next-body"),
    ]);
    input["sectionHeaderFooters"] = json!({"first":{"storyContent":{"header":{"blocks":[quote("header")]}}},"next":{"linkToPrevious":true}});
    let projected = prepare(input).unwrap();
    close(
        width(&projected["sectionHeaderFooters"]["first"]["storyContent"]["header"]["blocks"][0]),
        400.0,
    );
    assert_eq!(projected["contentControls"].as_array().unwrap().len(), 1);
}

#[test]
fn merged_grid_missing_indices_and_continuation_blocks_use_actual_spans_and_inherited_margins() {
    let merged = json!({"id":"merged","rowSpan":2,"colSpan":2,"style":{"margin":{"top":0,"bottom":0,"left":7,"right":3},
      "nativeContinuationContent":{"1":{"version":1,"ownerCellId":"merged","rowId":"r1","colSpan":2,"blocks":[quote("continued")]}}},"blocks":[quote("merged-quote")]});
    let input = model(vec![
        json!({"id":"outer","type":"table","runs":[],"metadata":{"table":{"columnWidths":[100,200,300],"style":{"cellMargin":{"top":0,"right":11,"bottom":0,"left":13}},
      "rows":[{"id":"r0","cells":[merged,{"id":"right0","rowSpan":1,"colSpan":1,"style":{},"blocks":[quote("right-quote")]}]},
      {"id":"r1","cells":[{"id":"right1","rowSpan":1,"colSpan":1,"style":{},"blocks":[quote("last-quote")]}]}]}}}),
    ]);
    let projected = prepare(input).unwrap();
    let rows = &table(&projected["blocks"][0])["rows"];
    close(width(&rows[0]["cells"][0]["blocks"][0]), 290.0);
    close(width(&rows[0]["cells"][1]["blocks"][0]), 276.0);
    close(width(&rows[1]["cells"][0]["blocks"][0]), 276.0);
    close(
        width(&rows[0]["cells"][0]["style"]["nativeContinuationContent"]["1"]["blocks"][0]),
        290.0,
    );
}

#[test]
fn nested_columns_and_code_gutter_pass_the_same_actual_inner_width_to_the_next_container() {
    let case = json!({"ratios":[1,1],"minimums":[0,0],"gap":20,"responsive":"shrink"});
    let mut columns = group(&case, "columns");
    columns["columns"]["columns"][1]["blocks"] = json!([{"id":"code","type":"code","level":0,"runs":[],"style":{},"metadata":{},"code":{"language":"rust","showLineNumbers":true,"tabSize":4,"wrap":true},"children":[quote("inner")]}]);
    let projected = prepare(model(vec![columns])).unwrap();
    let cells = &table(&projected["blocks"][0])["rows"][0]["cells"];
    close(width(&cells[0]["blocks"][0]), 324.0);
    let code = &cells[1]["blocks"][0];
    close(width(code), 324.0);
    close(
        width(&table(code)["rows"][0]["cells"][1]["blocks"][0]),
        268.0,
    );
}

#[test]
fn footnote_section_columns_endnote_destination_and_shared_special_story_widths_are_distinct() {
    let mut first = paragraph("reference");
    first["runs"] = json!([{"text":"1","metadata":{"note":{"type":"footnote","noteId":"fn"}}},{"text":"i","metadata":{"note":{"type":"endnote","noteId":"en"}}}]);
    let mut input = model(vec![
        first,
        json!({"id":"next","type":"sectionBreak","sectionBreak":{"type":"nextPage","setup":{"width":600}},"runs":[]}),
        paragraph("tail"),
    ]);
    input["sectionSetup"] =
        json!({"columnCount":2,"columnGap":20,"noteProperties":{"footnote":{"columnCount":3}}});
    input["footnotes"] = json!({"fn":{"id":"fn","content":{"blocks":[quote("footnote")]}}});
    input["endnotes"] = json!({"en":{"id":"en","content":{"blocks":[quote("endnote")]}}});
    input["noteSettings"] = json!({"footnote":{"separator":{"blocks":[quote("separator")]}}});
    let projected = prepare(input).unwrap();
    close(
        width(&projected["footnotes"]["fn"]["content"]["blocks"][0]),
        (700.0 - 96.0) / 3.0,
    );
    close(
        width(&projected["endnotes"]["en"]["content"]["blocks"][0]),
        500.0,
    );
    close(
        width(&projected["noteSettings"]["footnote"]["separator"]["blocks"][0]),
        500.0,
    );
}

#[test]
fn endnote_structures_and_merged_objects_use_the_narrowest_destination_column() {
    let mut first = paragraph("reference");
    first["runs"] = json!([{"text":"i","metadata":{"note":{"type":"endnote","noteId":"note"}}}]);
    let mut input = model(vec![
        first,
        json!({"id":"next","type":"sectionBreak","sectionBreak":{"type":"nextPage","setup":{
        "width":600,"columnProperties":[{"width":120,"paddingEnd":20},{"width":350,"paddingEnd":0}]}},"runs":[]}),
        paragraph("tail"),
    ]);
    let image = json!({"id":"endnote-image","type":"image","runs":[],"metadata":{"image":{
        "src":"data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==",
        "width":16,"height":16,"alt":"Endnote pixel"}}});
    let merged = json!({"id":"endnote-table","type":"table","runs":[],"metadata":{"table":{
        "columnWidths":[60,60],"rows":[{"id":"endnote-row","cells":[{"id":"endnote-cell",
        "rowSpan":1,"colSpan":2,"style":{"margin":{"top":0,"right":3,"bottom":0,"left":7}},
        "blocks":[quote("endnote-nested-quote"),image]}]}]}}});
    input["endnotes"] =
        json!({"note":{"id":"note","content":{"blocks":[quote("endnote-quote"),merged]}}});
    input["blocks"]
        .as_array_mut()
        .unwrap()
        .push(quote("destination-body-quote"));
    let original = input.clone();
    let projected = prepare(input).unwrap();
    let note_blocks = &projected["endnotes"]["note"]["content"]["blocks"];
    close(width(&note_blocks[0]), 120.0);
    let cell = &table(&note_blocks[1])["rows"][0]["cells"][0];
    assert_eq!(cell["colSpan"], 2);
    close(width(&cell["blocks"][0]), 110.0);
    assert_eq!(
        cell["blocks"][1]["metadata"]["image"]["alt"],
        "Endnote pixel"
    );
    close(
        width(projected["blocks"].as_array().unwrap().last().unwrap()),
        120.0,
    );
    let (bytes, warnings) = crate::export_docx_bytes(&original.to_string()).unwrap();
    assert!(warnings.is_empty(), "{warnings:?}");
    let notes = part(&bytes, "word/endnotes.xml");
    assert!(
        notes.contains("<w:gridCol w:w=\"1800\"/>"),
        "endnote uses the actual column"
    );
    let note_xml = conditional_format_xml::parse(&notes).expect("valid native endnote XML");
    let merged = note_xml
        .descendants("tc")
        .into_iter()
        .find(|cell| {
            cell.children.iter().any(|properties| {
                properties.is(WORD_NS, "tcPr")
                    && properties.children.iter().any(|span| {
                        span.is(WORD_NS, "gridSpan")
                            && span.attribute_ns(WORD_NS, "val") == Some("2")
                    })
            })
        })
        .expect("native endnote cell spanning two columns");
    let drawings = merged.descendants("drawing");
    assert_eq!(
        drawings.len(),
        1,
        "the merged cell keeps its native drawing"
    );
    assert!(
        drawings[0]
            .descendants("docPr")
            .iter()
            .any(|properties| { properties.attribute_ns("", "descr") == Some("Endnote pixel") }),
        "the merged cell keeps its picture description"
    );
    let relationships = part(&bytes, "word/_rels/endnotes.xml.rels");
    assert!(
        relationships.contains("/image\"") && relationships.contains("media/"),
        "the endnote part must own the embedded picture relationship"
    );
    assert!(part(&bytes, "word/document.xml").contains("<w:gridCol w:w=\"1800\"/>"));
    let document =
        super::super::source_xml::parse_xml(&part(&bytes, "word/document.xml"), true).unwrap();
    fn has_narrow_column(element: &super::super::source_xml::Element) -> bool {
        element.is_word("col") && element.attribute("w") == Some("1800")
            || element.children().any(has_narrow_column)
    }
    assert!(
        has_narrow_column(&document),
        "the body keeps its actual narrow column regardless of XML attribute order"
    );
}

#[test]
fn native_stack_rows_retain_independent_current_contents_real_gap_and_minimum_height() {
    let case = json!({"ratios":[1,1,1],"minimums":[50,100,150],"gap":20,"responsive":"stack"});
    let mut input = model(vec![group(&case, "columns")]);
    input["page"]["width"] = json!(340);
    let projected = prepare(input).unwrap();
    let layout = table(&projected["blocks"][0]);
    assert_eq!(layout["columnWidths"], json!([240.0]));
    assert_eq!(layout["rows"].as_array().unwrap().len(), 3);
    for index in 0..3 {
        assert_eq!(
            layout["rows"][index]["cells"][0]["blocks"][0]["id"],
            json!(format!("columns-q{index}"))
        );
    }
    assert_eq!(layout["rows"][0]["height"], 92.0);
    assert_eq!(layout["rows"][2]["height"], 72.0);
    assert_eq!(
        layout["rows"][0]["cells"][0]["style"]["margin"]["bottom"],
        20.0
    );
    let descriptor = &projected["contentControls"]
        .as_array()
        .unwrap()
        .last()
        .unwrap()["metadata"]["officeStructure"]["presentation"];
    assert_eq!(descriptor["mode"], "stacked");
    assert_eq!(descriptor["hostWidth"], 240.0);
}

#[test]
fn native_shrink_keeps_minima_and_gap_as_visible_overflow_instead_of_rejecting_the_group() {
    let case = json!({"ratios":[1,1],"minimums":[150,100],"gap":20,"responsive":"shrink"});
    let mut input = model(vec![group(&case, "columns")]);
    input["page"]["width"] = json!(300);
    let projected = prepare(input).unwrap();
    let layout = table(&projected["blocks"][0]);
    assert_eq!(layout["rows"].as_array().unwrap().len(), 1);
    close(width(&projected["blocks"][0]), 270.0);
    close(width(&layout["rows"][0]["cells"][0]["blocks"][0]), 134.0);
    close(width(&layout["rows"][0]["cells"][1]["blocks"][0]), 84.0);
}

#[test]
fn changing_page_width_reflows_retained_horizontal_native_columns_to_stack_without_losing_source_styles()
 {
    let case = json!({"ratios":[1,1],"minimums":[300,300],"gap":20,"responsive":"stack"});
    let mut block = group(&case, "columns");
    let author = super::author(&block).unwrap();
    let mut retained = layout::table(&block, 700.0, &[1, 1]).unwrap();
    retained["rows"][0]["cells"][1]["style"]["nativeProperties"] = json!({"future":"keep"});
    block["metadata"]["officeStructureNative"] =
        json!({"version":1,"hostWidth":700.0,"author":author,"table":retained});
    let mut input = model(vec![block]);
    input["page"]["width"] = json!(600);
    let projected = prepare(input).unwrap();
    let layout = table(&projected["blocks"][0]);
    assert_eq!(layout["rows"].as_array().unwrap().len(), 2);
    assert_eq!(
        layout["rows"][1]["cells"][0]["style"]["nativeProperties"]["future"],
        "keep"
    );
    assert_eq!(
        layout["rows"][0]["cells"][0]["blocks"][0]["id"],
        "columns-q0"
    );
    assert_eq!(
        layout["rows"][1]["cells"][0]["blocks"][0]["id"],
        "columns-q1"
    );
}

#[test]
fn modern_geometry_uses_the_existing_canvas_fixed_margin_and_document_width_contract() {
    let mut input = model(vec![quote("modern")]);
    input["metadata"] = json!({"documentFlavor":2});
    input["sectionSetup"] = json!({"width":500,"marginLeft":0,"marginRight":0});
    let projected = prepare(input).unwrap();
    close(width(&projected["blocks"][0]), 800.0 - 400.0 / 3.0);
}

#[test]
fn ordinary_tables_without_modern_structures_also_receive_their_actual_section_host_width() {
    let ordinary = json!({"id":"ordinary","type":"table","runs":[],"metadata":{"table":{"rows":[{"cells":[{"rowSpan":1,"colSpan":1,"style":{},"blocks":[paragraph("inside")]}]}]}}});
    let mut input = model(vec![
        json!({"id":"next","type":"sectionBreak","sectionBreak":{"type":"nextPage","setup":{"width":600,"columnCount":2,"columnGap":20}},"runs":[]}),
        ordinary,
    ]);
    input["sectionSetup"] = json!({"columnCount":1});
    let bytes = crate::export_docx_bytes(&input.to_string()).unwrap().0;
    let xml = part(&bytes, "word/document.xml");
    assert!(xml.contains("<w:gridCol w:w=\"3600\"/>"));
}
