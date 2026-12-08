//! Writer -> ZIP/native projection -> parser author contracts.
use std::io::{Cursor, Read, Write};
use office_io_common::{conditional_format_xml::{self as xml, Element}, sheet_watermark as contract};
use serde_json::{Value, json};

const PNG: &str = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==";
const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
fn model(repeat: bool) -> Value {
    let author = json!({"version":1,"type":"text","config":{"text":{
        "x":60,"y":36,"repeat":repeat,"spacingX":200,"spacingY":100,"rotate":-30,"opacity":0.15,
        "fontSize":16,"color":"rgb(0,0,0)","bold":false,"italic":false,"direction":"ltr","content":"作者 <&> 😀"
    }}});
    let watermark: contract::Watermark = serde_json::from_value(author.clone()).unwrap();
    json!({"kind":"workbook","id":"watermark-native","name":"Watermark","watermark":author,
        "officeSheetWatermarkTile":{"source":format!("data:image/png;base64,{PNG}"),"width":40.5,"height":20.25,"offsetX":-0.25,"offsetY":36.125,"repeat":repeat,
            "authorFingerprint":contract::author_fingerprint(&watermark).unwrap()},
        "sheets":[{"id":"data","name":"Data","rowCount":10,"columnCount":4,"defaultRowHeight":20,"defaultColumnWidth":40,"defaultRowAutoHeight":false,
            "cells":{"0:0":{"row":0,"col":0,"value":"Opaque cell remains readable","style":{"fill":"#FFFFFF"}}}}]})
}
fn encode(value: &Value) -> Vec<u8> { office_writer::export_xlsx_bytes(&value.to_string()).unwrap().0 }
fn parsed(bytes: &[u8]) -> Value { serde_json::to_value(crate::parser::parse_office_bytes(bytes, "watermark.xlsx").unwrap()).unwrap() }
fn text(bytes: &[u8], name: &str) -> String {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap(); let mut value = String::new();
    archive.by_name(name).unwrap().read_to_string(&mut value).unwrap(); value
}
fn part(bytes: &[u8], name: &str) -> Element { xml::parse(&text(bytes, name)).unwrap() }
fn child<'a>(node: &'a Element, namespace: &str, name: &str) -> &'a Element { node.children.iter().find(|child| child.is(namespace, name)).unwrap() }
fn native_shape(bytes: &[u8]) -> Element {
    let drawing = part(bytes, "xl/drawings/drawing1.xml");
    drawing.children.iter().find_map(|anchor| anchor.children.iter().find(|node| node.is(contract::DRAWING_NS, "sp"))).unwrap().clone()
}
fn rewrite(bytes: &[u8], mut edit: impl FnMut(String, Vec<u8>) -> Option<(String, Vec<u8>)>) -> Vec<u8> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap(); let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap(); let name = entry.name().unwrap().into_owned(); let mut content = Vec::new(); entry.read_to_end(&mut content).unwrap();
        if let Some((name, content)) = edit(name, content) { writer.start_file(name, options).unwrap(); writer.write_all(&content).unwrap(); }
    }
    writer.finish().unwrap().into_inner()
}
fn rewrite_text(bytes: &[u8], path: &str, edit: impl Fn(String) -> String) -> Vec<u8> {
    rewrite(bytes, |name, content| { let content = if name == path { edit(String::from_utf8(content).unwrap()).into_bytes() } else { content }; Some((name, content)) })
}
fn rejected_source(bytes: &[u8]) -> String {
    crate::parser::parse_office_bytes(bytes, "edited-watermark.xlsx").unwrap_err().error.details.unwrap_or_default()
}

fn excel_resave_projection(bytes: &[u8]) -> Vec<u8> {
    let bytes = rewrite_text(bytes, "xl/drawings/drawing1.xml", |xml| xml
        .replace("<xdr:sp>", r#"<xdr:sp macro="" textlink="">"#)
        .replace(r#"<xdr:cNvPr id="1" name="Office Studio Watermark"/>"#,
            r#"<xdr:cNvPr id="2" name="Office Studio Watermark"><a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{00000000-0008-0000-0000-000002000000}"/></a:ext></a:extLst></xdr:cNvPr>"#)
        .replace(r#"r:embed="rIdWatermarkTile""#, r#"r:embed="rId1""#));
    rewrite_text(&bytes, "xl/drawings/_rels/drawing1.xml.rels", |xml| {
        xml.replace(r#"Id="rIdWatermarkTile""#, r#"Id="rId1""#)
    })
}

#[test]
fn excel_resaved_projection_restores_v1_watermarks_with_reassigned_native_ids() {
    for repeat in [true, false] {
        let value = model(repeat);
        let bytes = excel_resave_projection(&encode(&value));
        let drawing = text(&bytes, "xl/drawings/drawing1.xml");
        assert!(drawing.contains("a16:creationId") && drawing.contains(r#"r:embed="rId1""#));
        assert_eq!(parsed(&bytes)["payload"]["data"]["watermark"], value["watermark"]);
    }
}

#[test]
fn resaved_watermarks_still_require_the_original_visual_and_a_unique_typed_projection() {
    let bytes = excel_resave_projection(&encode(&model(true)));
    let drawing_path = "xl/drawings/drawing1.xml";
    for (from, to) in [
        (r#"macro="""#, r#"macro="AssignedMacro""#),
        (r#"textlink="""#, r#"textlink="Sheet1!A1""#),
        ("drawing/2014/main", "drawing/2019/main"),
        ("</a:extLst>", r#"<a:ext uri="unrecognized"/></a:extLst>"#),
        (r#"tx="-2381""#, r#"tx="0""#),
        (r#"sx="4050000""#, r#"sx="100000""#),
        (r#"r:embed="rId1""#, r#"r:embed="missing""#),
    ] {
        let changed = rewrite_text(&bytes, drawing_path, |xml| {
            assert!(xml.contains(from)); xml.replace(from, to)
        });
        assert!(rejected_source(&changed).contains("SHEET_WATERMARK_SOURCE_INVALID"), "{from}");
    }

    let duplicate = rewrite_text(&bytes, drawing_path, |xml| {
        let (prefix, _) = xml.split_once("<xdr:absoluteAnchor").unwrap();
        let (anchor, _) = xml[prefix.len()..].split_once("</xdr:absoluteAnchor>").unwrap();
        let second = anchor.replace(r#"id="2""#, r#"id="1""#);
        xml.replace("</xdr:wsDr>", &format!("{second}</xdr:absoluteAnchor></xdr:wsDr>"))
    });
    assert!(rejected_source(&duplicate).contains("duplicate native watermark anchors"));

    let external = rewrite_text(&bytes, "xl/drawings/_rels/drawing1.xml.rels", |xml| {
        xml.replace(r#"Target="../media/officeWatermark.png""#, r#"Target="https://example.test/tile.png" TargetMode="External""#)
    });
    assert!(rejected_source(&external).contains("internal typed relationship"));
}

#[test]
fn watermark_is_a_real_top_drawing_tile_not_a_worksheet_background_or_cell_style() {
    let value = model(true); let bytes = encode(&value); let shape = native_shape(&bytes);
    let fill = child(child(&shape, contract::DRAWING_NS, "spPr"), DRAWING, "blipFill");
    assert!(fill.children.iter().any(|node| node.is(DRAWING, "tile")));
    assert!(!text(&bytes, "xl/worksheets/sheet1.xml").contains("<picture"));
    let reopened = parsed(&bytes); assert_eq!(reopened["payload"]["data"]["watermark"], value["watermark"]);
    assert_eq!(reopened["payload"]["data"]["sheets"][0]["cells"][0]["value"], "Opaque cell remains readable");
}

#[test]
fn nonrepeating_tile_uses_one_stretched_rotated_bitmap_without_second_alpha_or_rotation() {
    let bytes = encode(&model(false)); let shape = native_shape(&bytes); let properties = child(&shape, contract::DRAWING_NS, "spPr");
    let fill = child(properties, DRAWING, "blipFill"); assert!(fill.children.iter().any(|node| node.is(DRAWING, "stretch")));
    assert!(!fill.children.iter().any(|node| node.is(DRAWING, "tile")));
    assert!(!shape.render().contains("alpha")); assert!(!child(properties, DRAWING, "xfrm").attrs.contains_key("rot"));
    assert_eq!(parsed(&bytes)["payload"]["data"]["watermark"], model(false)["watermark"]);
}

#[test]
fn writer_requires_a_current_prepared_tile_and_does_not_accept_orphan_or_stale_preparation() {
    let mut value = model(true); value.as_object_mut().unwrap().remove("officeSheetWatermarkTile");
    assert!(office_writer::export_xlsx_bytes(&value.to_string()).unwrap_err().message.contains("PREPARATION_REQUIRED"));
    value = model(true); value["watermark"]["config"]["text"]["content"] = json!("new author");
    assert!(office_writer::export_xlsx_bytes(&value.to_string()).unwrap_err().message.contains("STALE_TILE"));
    value = model(true); value.as_object_mut().unwrap().remove("watermark");
    assert!(office_writer::export_xlsx_bytes(&value.to_string()).unwrap_err().message.contains("orphan"));
}

#[test]
fn ordinary_hidden_sheets_share_one_embedded_png_and_have_independent_current_projections() {
    let mut value = model(true); let mut peer = value["sheets"][0].clone(); peer["id"] = json!("hidden"); peer["name"] = json!("Hidden"); peer["visible"] = json!(false);
    value["sheets"].as_array_mut().unwrap().push(peer); let bytes = encode(&value);
    let source = contract::WatermarkSource::from_xml(&text(&bytes, contract::PART_NAME)).unwrap(); assert_eq!(source.projections.len(), 2);
    let mut archive = zip::ZipArchive::new(Cursor::new(&bytes)).unwrap(); let mut images = 0;
    for index in 0..archive.len() { if archive.by_index(index).unwrap().name().unwrap().starts_with("xl/media/") { images += 1; } }
    assert_eq!(images, 1); assert_eq!(parsed(&bytes)["payload"]["data"]["watermark"], value["watermark"]);
}

#[test]
fn repeated_native_extent_composes_hidden_filter_and_outline_causes_without_double_subtraction() {
    let mut value = model(true); let sheet = &mut value["sheets"][0];
    sheet["hiddenRows"] = json!([1]); sheet["rowHiddenSpans"] = json!([{"start":2,"end":3,"value":true}]); sheet["hiddenColumns"] = json!([1]);
    sheet["autoFilter"] = json!({"range":{"startRow":0,"endRow":9,"startCol":0,"endCol":0},"columns":{},"filteredRows":[3,4]});
    sheet["outline"] = json!({"summaryAbove":false,"summaryLeft":false,"groups":[
        {"id":"rows","axis":"row","start":5,"end":6,"collapsed":true},{"id":"cols","axis":"column","start":2,"end":2,"collapsed":true}]});
    let drawing = part(&encode(&value), "xl/drawings/drawing1.xml"); let anchor = child(&drawing, contract::DRAWING_NS, "absoluteAnchor");
    let extent = child(anchor, contract::DRAWING_NS, "ext"); assert_eq!(extent.attrs["cx"], (80 * 9525).to_string()); assert_eq!(extent.attrs["cy"], (80 * 9525).to_string());
}

#[test]
fn changed_native_fill_or_geometry_cannot_restore_stale_author_configuration() {
    let bytes = encode(&model(true));
    for (from, to) in [("name=\"Office Studio Watermark\"", "name=\"Edited\""), ("tx=\"-2381\"", "tx=\"0\""), ("sx=\"4050000\"", "sx=\"100000\"")] {
        let changed = rewrite_text(&bytes, "xl/drawings/drawing1.xml", |xml| { assert!(xml.contains(from)); xml.replace(from, to) });
        assert!(rejected_source(&changed).contains("SHEET_WATERMARK_SOURCE_INVALID"));
    }
}

#[test]
fn changed_actual_png_cannot_be_hidden_by_an_unchanged_source_relationship_or_author_snapshot() {
    let bytes = rewrite(&encode(&model(true)), |name, mut bytes| { if name == "xl/media/officeWatermark.png" { let last = bytes.len() - 1; bytes[last] ^= 1; } Some((name, bytes)) });
    assert!(rejected_source(&bytes).contains("native watermark bitmap changed"));
}

#[test]
fn an_external_image_relationship_is_rejected_before_applying_the_old_author_source() {
    let bytes = rewrite_text(&encode(&model(true)), "xl/drawings/_rels/drawing1.xml.rels", |xml| xml.replace("Target=\"../media/officeWatermark.png\"", "Target=\"https://example.test/watermark.png\" TargetMode=\"External\""));
    assert!(rejected_source(&bytes).contains("SHEET_WATERMARK_SOURCE_INVALID"));
}

#[test]
fn relocation_of_source_and_drawing_parts_uses_opc_relationships_instead_of_hardcoded_paths() {
    let bytes = rewrite(&encode(&model(true)), |mut name, bytes| {
        if name == contract::PART_NAME { name = "customXml/relocated-watermark.xml".into(); }
        else if name == "xl/drawings/drawing1.xml" { name = "xl/art/watermark.xml".into(); }
        else if name == "xl/drawings/_rels/drawing1.xml.rels" { name = "xl/art/_rels/watermark.xml.rels".into(); }
        let content = if name.ends_with(".rels") || name == "[Content_Types].xml" {
            String::from_utf8(bytes).unwrap().replace("customXml/officeSheetWatermark.xml", "customXml/relocated-watermark.xml")
                .replace("xl/drawings/drawing1.xml", "xl/art/watermark.xml").replace("../drawings/drawing1.xml", "../art/watermark.xml").into_bytes()
        } else { bytes };
        Some((name, content))
    });
    assert_eq!(parsed(&bytes)["payload"]["data"]["watermark"], model(true)["watermark"]);
}

#[test]
fn native_renaming_and_xml_prefix_changes_preserve_an_untouched_projection() {
    let bytes = rewrite_text(&encode(&model(true)), "xl/workbook.xml", |xml| xml.replace("name=\"Data\"", "name=\"Renamed\""));
    let bytes = rewrite_text(&bytes, "xl/drawings/drawing1.xml", |xml| xml.replace("xdr:", "sheetDrawing:").replace("xmlns:xdr", "xmlns:sheetDrawing"));
    assert_eq!(parsed(&bytes)["payload"]["data"]["watermark"], model(true)["watermark"]);
}

#[test]
fn image_author_profiles_reopen_with_actual_embedded_resource_bytes_and_original_url_metadata() {
    let mut value = model(true); let source = format!("data:image/png;base64,{PNG}");
    value["watermark"] = json!({"version":1,"type":"image","config":{"image":{"x":60,"y":36,"repeat":true,"spacingX":200,"spacingY":100,
        "rotate":0,"opacity":0.15,"url":source,"width":100,"height":100,"maintainAspectRatio":true,"originRatio":1,"resource":{
            "id":"image-author","name":"watermark.png","source":source,"mimeType":"image/png","width":1,"height":1,"byteLength":office_io_common::document_custom_xml::decode_resource(PNG).unwrap().len(),
            "metadata":{"originalSourceUrl":"https://example.test/original.png","author":["<&>",null,false]}}}}});
    let watermark = serde_json::from_value(value["watermark"].clone()).unwrap();
    value["officeSheetWatermarkTile"]["authorFingerprint"] = json!(contract::author_fingerprint(&watermark).unwrap());
    assert_eq!(parsed(&encode(&value))["payload"]["data"]["watermark"], value["watermark"]);
}

#[test]
fn an_unwatermarked_workbook_writes_no_watermark_artifacts_and_returns_no_invented_author_profile() {
    let mut value = model(true); value.as_object_mut().unwrap().remove("watermark"); value.as_object_mut().unwrap().remove("officeSheetWatermarkTile");
    let bytes = encode(&value); assert!(zip::ZipArchive::new(Cursor::new(&bytes)).unwrap().by_name(contract::PART_NAME).is_err());
    assert!(parsed(&bytes)["payload"]["data"].get("watermark").is_none());
}
