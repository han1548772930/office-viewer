//! Real ZIP/native print/writer/parser contracts.
use std::io::{Cursor, Read, Write};
use serde_json::{Value, json};
use office_io_common::{sheet_print as contract, conditional_format_xml as xml};

#[path = "sheet_print_fit_tests.rs"]
mod fit_tests;

fn model() -> Value {
    let print = contract::normalize(json!({"version":1,"layout":{"paperSize":"Letter","direction":"Landscape","scale":"FitWidth","pageOrder":"downThenOver",
        "margin":"Custom","marginCustom":{"top":48,"bottom":60,"left":24,"right":36}},
        "render":{"gridlines":false,"hAlign":"Middle","rowColumnHeadings":true,"isCustomHeaderFooter":true,
            "headerFooterSetting":{"topLeft":"A & B","topCenter":"@WorkbookTitle","topRight":"@WorksheetTitle","bottomLeft":"@DateB","bottomCenter":"@Page / @TotalPage","bottomRight":"@TimeD"}},
        "sheets":{"data":{"printAreas":[{"startRow":1,"endRow":9,"startCol":2,"endCol":5}],"repeatRows":{"start":0,"end":1},"repeatColumns":{"start":0,"end":0},"rowBreaks":[5,8],"columnBreaks":[4],"firstPageNumber":3}}})).unwrap();
    json!({"kind":"workbook","id":"print","name":"Print Book","sheets":[{"id":"data","name":"Data ' & More","cells":{"A1":{"value":"print"}}}],"printSettings":print})
}
fn encode(value: &Value) -> Vec<u8> { office_writer::export_xlsx_bytes(&value.to_string()).unwrap().0 }
fn payload(bytes: &[u8]) -> Value { serde_json::to_value(crate::parser::parse_office_bytes(bytes,"print.xlsx").unwrap()).unwrap()["payload"]["data"].clone() }
fn text(bytes: &[u8],path: &str) -> String {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap(); let mut text = String::new(); archive.by_name(path).unwrap().read_to_string(&mut text).unwrap(); text
}
fn rewrite(bytes: &[u8],mut edit: impl FnMut(String,Vec<u8>)->Option<(String,Vec<u8>)>) -> Vec<u8> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap(); let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    for index in 0..archive.len() { let mut part = archive.by_index(index).unwrap(); let name = part.name().unwrap().into_owned(); let mut bytes = Vec::new(); part.read_to_end(&mut bytes).unwrap();
        if let Some((name,bytes)) = edit(name,bytes) { writer.start_file(name,options).unwrap(); writer.write_all(&bytes).unwrap(); }
    } writer.finish().unwrap().into_inner()
}
fn edit_text(bytes: &[u8],path: &str,edit: impl Fn(String)->String) -> Vec<u8> {
    rewrite(bytes,|name,bytes| { let bytes = if name == path {edit(String::from_utf8(bytes).unwrap()).into_bytes()} else {bytes}; Some((name,bytes)) })
}
fn remove_source(bytes: &[u8]) -> Vec<u8> {
    let bytes = rewrite(bytes,|name,bytes| (name != contract::PART_NAME).then_some((name,bytes)));
    edit_text(&bytes,"xl/_rels/workbook.xml.rels",|source| { let mut root = xml::parse(&source).unwrap(); root.replace_children(|n| n.attribute_ns("","Id") == Some("rIdSheetPrint"),Vec::new()); root.render() })
}
fn with_printer_settings(bytes: &[u8]) -> Vec<u8> {
    let bytes = edit_text(bytes,"xl/worksheets/sheet1.xml",|xml| xml.replace("<pageSetup ","<pageSetup r:id=\"printerOriginal\" "));
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap(); let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    for index in 0..archive.len() { let mut part = archive.by_index(index).unwrap(); let name = part.name().unwrap().into_owned(); let mut content = Vec::new(); part.read_to_end(&mut content).unwrap(); writer.start_file(name,options).unwrap(); writer.write_all(&content).unwrap(); }
    writer.start_file("xl/worksheets/_rels/sheet1.xml.rels",options).unwrap();
    writer.write_all(b"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"printerOriginal\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings\" Target=\"../printerSettings/original.bin\"/></Relationships>").unwrap();
    writer.start_file("xl/printerSettings/original.bin",options).unwrap(); writer.write_all(b"test DEVMODE\0\x01\x02\xff").unwrap(); writer.finish().unwrap().into_inner()
}
fn model_from_print_import(imported: &Value) -> Value {
    let source = &imported["printSettings"]["sheets"][0]; let mut value = model();
    value["sheets"][0]["id"] = source["id"].clone(); value["sheets"][0]["name"] = source["sheetName"].clone();
    value["sheets"][0]["metadata"] = json!({"printOfficeSource":{"version":1,"sheetName":source["sheetName"],"native":source["native"],"baseline":source["baseline"],"unresolved":source["unresolved"]}});
    value["printSettings"] = imported["printSettings"]["settings"].clone(); value
}
fn with_header_picture(bytes: &[u8]) -> Vec<u8> {
    const PNG: &str = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==";
    let bytes = edit_text(bytes,"xl/worksheets/sheet1.xml",|xml| xml.replace("</oddHeader>","&amp;G</oddHeader>").replace("</worksheet>","<legacyDrawingHF r:id=\"originalHeader\"/></worksheet>"));
    let bytes = edit_text(&bytes,"[Content_Types].xml",|xml| xml.replace("</Types>","<Default Extension=\"png\" ContentType=\"image/png\"/><Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/></Types>"));
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap(); let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    for index in 0..archive.len() { let mut part = archive.by_index(index).unwrap(); let name = part.name().unwrap().into_owned(); let mut content = Vec::new(); part.read_to_end(&mut content).unwrap(); writer.start_file(name,options).unwrap(); writer.write_all(&content).unwrap(); }
    for (path,content) in [
        ("xl/worksheets/_rels/sheet1.xml.rels","<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"originalHeader\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/originalHeader.vml\"/></Relationships>"),
        ("xl/drawings/originalHeader.vml","<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\"><v:shapetype id=\"_x0000_t75\"/><v:shape id=\"LH\" type=\"#_x0000_t75\" style=\"width:40pt;height:20pt\"><v:imagedata o:relid=\"imageOriginal\" o:title=\"Header logo\"/></v:shape></xml>"),
        ("xl/drawings/_rels/originalHeader.vml.rels","<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"imageOriginal\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/headerOriginal.png\"/></Relationships>"),
    ] { writer.start_file(path,options).unwrap(); writer.write_all(content.as_bytes()).unwrap(); }
    writer.start_file("xl/media/headerOriginal.png",options).unwrap(); writer.write_all(&office_io_common::document_custom_xml::decode_resource(PNG).unwrap()).unwrap(); writer.finish().unwrap().into_inner()
}
fn with_header_drawingml(bytes: &[u8]) -> Vec<u8> {
    let bytes = with_header_picture(bytes);
    rewrite(&bytes,|mut name,bytes| {
        let content = if name == "xl/drawings/originalHeader.vml" {
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="381000" cy="190500"/><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1" name="Header drawing"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:blipFill><a:blip r:embed="imageOriginal"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></xdr:spPr></xdr:sp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"#.as_bytes().to_vec()
        } else if name == "xl/worksheets/sheet1.xml" {
            String::from_utf8(bytes).unwrap().replace("<legacyDrawingHF r:id=\"originalHeader\"/>","<drawingHF r:id=\"originalHeader\" lho=\"1\" lhf=\"1\"/>").into_bytes()
        } else if name.ends_with(".rels") { String::from_utf8(bytes).unwrap().replace("originalHeader.vml","originalHeader.xml").replace("/vmlDrawing\"","/drawing\"").into_bytes() }
        else if name == "[Content_Types].xml" { String::from_utf8(bytes).unwrap().replace("</Types>","<Override PartName=\"/xl/drawings/originalHeader.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/></Types>").into_bytes() }
        else {bytes};
        name = name.replace("originalHeader.vml","originalHeader.xml"); Some((name,content))
    })
}

fn native_header_layout_fixture() -> Vec<u8> {
    let bytes = with_header_picture(&remove_source(&encode(&model())));
    edit_text(&bytes, "xl/worksheets/sheet1.xml", |mut source| {
        let start = source.find("<headerFooter").expect("fixture has header");
        let end = source[start..].find("</headerFooter>").expect("fixture has header end") + start + "</headerFooter>".len();
        source.replace_range(start..end, "<headerFooter differentOddEven=\"1\" differentFirst=\"1\" scaleWithDoc=\"0\" alignWithMargins=\"1\"><oddHeader>&amp;L&amp;G&amp;C&amp;\"Arial,Bold\"&amp;18Title &amp;A&amp;R&amp;KFF0000&amp;P</oddHeader><oddFooter>&amp;C&amp;P / &amp;N</oddFooter><evenHeader>&amp;REven</evenHeader><firstHeader>&amp;CFirst</firstHeader></headerFooter>");
        source
    })
}

#[test]
fn native_header_layout_projects_inline_picture_styles_variants_and_roundtrip() {
    let bytes = native_header_layout_fixture();
    let imported = payload(&bytes);
    let source = &imported["printSettings"]["sheets"][0];
    let header = &source["nativeHeaderFooter"];
    assert_eq!(header["sections"]["oddHeader"][0][0]["kind"], "picture", "left image token must bind LH");
    assert!((header["pictures"]["LH"]["width"].as_f64().expect("picture width") - 40.0 * 4.0 / 3.0).abs() < 1e-9, "VML points become CSS pixels without integer rounding");
    assert_eq!(header["sections"]["oddHeader"][1][0]["fontSize"], 24.0, "font size is physical points");
    assert_eq!(header["sections"]["oddHeader"][1][0]["bold"], true);
    assert_eq!(header["sections"]["oddHeader"][2][0]["color"], "#FF0000");
    assert_eq!(header["differentFirst"], true);
    assert_eq!(header["scaleWithDoc"], false);
    let reopened = payload(&encode(&model_from_print_import(&imported)));
    let restored = &reopened["printSettings"]["sheets"][0]["nativeHeaderFooter"];
    assert_eq!(restored, header, "reopening regenerates layout from the retained native source");
    if let Ok(path) = std::env::var("OFFICE_PRINT_HEADER_FIXTURE_DIR") {
        let path = std::path::Path::new(&path);
        std::fs::create_dir_all(path).expect("fixture directory");
        std::fs::write(path.join("native-header.xlsx"), bytes).expect("native browser fixture");
        std::fs::write(path.join("native-header-import.json"), imported.to_string()).expect("native DTO fixture");
    }
}

#[test]
fn native_header_layout_preserves_crop_and_refuses_unresolved_effects_or_external_images() {
    let bytes = native_header_layout_fixture();
    let cropped = edit_text(&bytes, "xl/drawings/originalHeader.vml", |xml| xml.replace("<v:imagedata ", "<v:imagedata cropleft=\"16384f\" cropbottom=\"0.1\" "));
    assert_eq!(payload(&cropped)["printSettings"]["sheets"][0]["nativeHeaderFooter"]["pictures"]["LH"]["crop"], json!([0.25, 0.0, 0.0, 0.1]));
    for edited in [
        edit_text(&bytes, "xl/drawings/originalHeader.vml", |xml| xml.replace("<v:imagedata ", "<v:imagedata gain=\"0.5\" ")),
        edit_text(&bytes, "xl/drawings/_rels/originalHeader.vml.rels", |xml| xml.replace("Target=\"../media/headerOriginal.png\"", "Target=\"https://example.test/logo.png\" TargetMode=\"External\"")),
        edit_text(&bytes, "xl/worksheets/sheet1.xml", |xml| xml.replace("Title ", "&amp;XTitle ")),
    ] {
        let imported = payload(&edited); let source = &imported["printSettings"]["sheets"][0];
        assert!(source["nativeHeaderFooter"].is_null(), "unsupported semantics must not receive a complete layout");
        assert!(source["unresolved"].as_array().expect("diagnostics").iter().any(|code| code == "SHEET_PRINT_NATIVE_RICH_HEADER"), "native diagnostics survive");
        assert!(source["native"]["headerFooterDrawing"].is_object(), "native resource remains available for reexport");
    }
}

#[test]
fn native_header_layout_accepts_office_picture_scaffolding_without_enabling_inactive_effects() {
    let bytes = native_header_layout_fixture();
    let bytes = edit_text(&bytes, "xl/drawings/originalHeader.vml", |xml| xml.replace("width:40pt", "position:absolute;left:0pt;top:0pt;margin-left:0pt;width:40pt")
        .replace("<v:imagedata", "<v:path/><v:fill on=\"f\" focussize=\"0,0\"/><v:stroke on=\"f\"/><v:imagedata"));
    assert!(payload(&bytes)["printSettings"]["sheets"][0]["nativeHeaderFooter"].is_object(), "disabled native picture scaffolding must not block a complete logo");
    let enabled = edit_text(&bytes, "xl/drawings/originalHeader.vml", |xml| xml.replace("<v:stroke on=\"f\"", "<v:stroke on=\"t\""));
    assert!(payload(&enabled)["printSettings"]["sheets"][0]["nativeHeaderFooter"].is_null(), "active unsupported stroke must retain its diagnostic");
}

#[test]
fn writes_real_native_page_setup_margins_repeat_titles_print_area_and_manual_breaks() {
    let bytes = encode(&model()); let sheet = xml::parse(&text(&bytes,"xl/worksheets/sheet1.xml")).unwrap();
    assert_eq!(sheet.child("pageSetup").unwrap().attribute_ns("","orientation"),Some("landscape"));
    assert_eq!(sheet.child("pageSetup").unwrap().attribute_ns("","fitToWidth"),Some("1"));
    assert_eq!(sheet.child("sheetPr").unwrap().child("pageSetUpPr").unwrap().attribute_ns("","fitToPage"),Some("1"));
    assert_eq!(sheet.child("pageMargins").unwrap().attribute_ns("","left"),Some("0.25"));
    assert_eq!(sheet.child("rowBreaks").unwrap().children[0].attribute_ns("","id"),Some("5"));
    let names = xml::parse(&text(&bytes,"xl/workbook.xml")).unwrap().child("definedNames").unwrap().clone();
    assert!(names.children.iter().any(|n| n.text == "'Data '' & More'!$C$2:$F$10"));
    assert!(names.children.iter().any(|n| n.text == "'Data '' & More'!$1:$2,'Data '' & More'!$A:$A"));
}
#[test]
fn untouched_native_projection_restores_exact_author_fields_and_native_identity_map() {
    let value = model(); let imported = payload(&encode(&value));
    assert_eq!(imported["printSettings"]["settings"],value["printSettings"]);
    assert_eq!(imported["printSettings"]["sheets"][0]["id"],"data");
    assert_eq!(imported["printSettings"]["sheets"][0]["officeSheetId"],1);
    assert!(imported["printSettings"]["retainedAuthors"].as_array().unwrap().is_empty());
}
#[test]
fn external_margin_edits_take_precedence_and_retain_the_previous_author_separately() {
    let bytes = edit_text(&encode(&model()),"xl/worksheets/sheet1.xml",|xml| xml.replace("left=\"0.25\"","left=\"1.25\""));
    let imported = payload(&bytes); let print = &imported["printSettings"];
    assert_eq!(print["settings"]["sheets"]["office-sheet-1"]["layout"]["marginCustom"]["left"].as_f64(),Some(120.0));
    assert_eq!(print["retainedAuthors"][0],model()["printSettings"]);
}
#[test]
fn native_only_file_reconstructs_print_areas_titles_and_header_tokens_without_sidecar() {
    let imported = payload(&remove_source(&encode(&model()))); let settings = &imported["printSettings"]["settings"]["sheets"]["office-sheet-1"];
    assert_eq!(settings["printAreas"],model()["printSettings"]["sheets"]["data"]["printAreas"]);
    assert_eq!(settings["repeatRows"],json!({"start":0,"end":1})); assert_eq!(settings["repeatColumns"],json!({"start":0,"end":0}));
    assert_eq!(settings["render"]["headerFooterSetting"]["topLeft"],"A & B");
    assert_eq!(settings["render"]["headerFooterSetting"]["topCenter"],"@WorkbookTitle");
}
#[test]
fn source_part_relocation_follows_the_current_opc_relationship() {
    let bytes = rewrite(&encode(&model()),|mut path,bytes| {
        if path == contract::PART_NAME {path = "customXml/movedPrint.xml".into();}
        let bytes = if path.ends_with(".rels") || path == "[Content_Types].xml" {String::from_utf8(bytes).unwrap().replace("officeSheetPrint.xml","movedPrint.xml").into_bytes()} else {bytes}; Some((path,bytes))
    }); assert_eq!(payload(&bytes)["printSettings"]["settings"],model()["printSettings"]);
}
#[test]
fn duplicate_native_print_nodes_fail_instead_of_selecting_an_arbitrary_setup() {
    let bytes = edit_text(&encode(&model()),"xl/worksheets/sheet1.xml",|xml| xml.replace("</worksheet>","<pageSetup paperSize=\"9\"/></worksheet>"));
    assert!(crate::parser::parse_office_bytes(&bytes,"duplicate-print.xlsx").is_err());
}
#[test]
fn a_workbook_without_authored_or_native_print_metadata_does_not_gain_a_print_snapshot() {
    let bytes = encode(&json!({"kind":"workbook","sheets":[{"id":"s","name":"Data","cells":{"A1":{"value":"a"}}}]}));
    assert!(payload(&bytes).get("printSettings").is_none());
}
#[test]
fn native_unknown_print_attributes_and_first_even_headers_remain_in_source() {
    let bytes = edit_text(&remove_source(&encode(&model())),"xl/worksheets/sheet1.xml",|xml| xml.replace("<pageSetup ","<pageSetup horizontalDpi=\"600\" ")
        .replace("differentOddEven=\"0\"","differentOddEven=\"1\"").replace("</headerFooter>","<evenHeader>&amp;C&amp;BAlternate</evenHeader></headerFooter>"));
    let imported = payload(&bytes); let source = &imported["printSettings"]["sheets"][0];
    assert!(source["native"]["nodes"]["pageSetup"].as_str().unwrap().contains("horizontalDpi=\"600\""));
    assert!(source["native"]["nodes"]["headerFooter"].as_str().unwrap().contains("Alternate"));
    assert!(source["unresolved"].as_array().unwrap().iter().any(|v| v == "SHEET_PRINT_NATIVE_PAGE_VARIANT_HEADER"));
}
#[test]
fn reserved_print_names_have_one_native_owner_and_new_author_areas_replace_imported_ones() {
    let mut value = model(); value["metadata"] = json!({"localDefinedNames":[{"name":"_xlnm.Print_Area","sheetId":"data","refersTo":"'Data '' & More'!$Z$1:$Z$9"}]});
    let bytes = encode(&value); let xml = text(&bytes,"xl/workbook.xml"); assert_eq!(xml.matches("name=\"_xlnm.Print_Area\"").count(),1); assert!(!xml.contains("$Z$1"));
}
#[test]
fn custom_paper_dimensions_and_scale_have_real_native_physical_values() {
    let mut value = model(); value["printSettings"]["layout"]["pageSizeCustom"] = json!({"w":960,"h":1440}); value["printSettings"]["layout"]["scale"] = json!("Custom"); value["printSettings"]["layout"]["customScale"] = json!(0.75);
    let bytes = encode(&value); let sheet = xml::parse(&text(&bytes,"xl/worksheets/sheet1.xml")).unwrap(); let setup = sheet.child("pageSetup").unwrap();
    assert_eq!(setup.attribute_ns("","paperWidth"),Some("10in")); assert_eq!(setup.attribute_ns("","paperHeight"),Some("15in")); assert_eq!(setup.attribute_ns("","scale"),Some("75"));
    assert_eq!(payload(&bytes)["printSettings"]["settings"],value["printSettings"]);
}
#[test]
fn native_full_column_and_row_print_areas_remain_compact_ranges() {
    let bytes = edit_text(&remove_source(&encode(&model())),"xl/workbook.xml",|xml| xml.replace("$C$2:$F$10","$A:$C"));
    assert_eq!(payload(&bytes)["printSettings"]["settings"]["sheets"]["office-sheet-1"]["printAreas"][0],json!({"startRow":0,"endRow":1048575,"startCol":0,"endCol":2}));
}
#[test]
fn overlong_native_headers_are_rejected_without_truncating_the_author_data() {
    let mut value = model(); value["printSettings"]["render"]["headerFooterSetting"]["topLeft"] = json!("word".repeat(100));
    let error = office_writer::export_xlsx_bytes(&value.to_string()).unwrap_err(); assert!(error.message.contains("SHEET_PRINT_HEADER_NATIVE_LIMIT"));
}
#[test]
fn native_printer_settings_bytes_get_a_real_rebound_relationship_on_reexport() {
    let bytes = with_printer_settings(&remove_source(&encode(&model()))); let imported = payload(&bytes); let printer = &imported["printSettings"]["sheets"][0]["native"]["printerSettings"];
    let expected = b"test DEVMODE\0\x01\x02\xff";
    assert_eq!(office_io_common::document_custom_xml::decode_resource(printer["dataBase64"].as_str().unwrap()).unwrap(),expected);
    let output = encode(&model_from_print_import(&imported)); let sheet = text(&output,"xl/worksheets/sheet1.xml"); assert!(sheet.contains("rIdOfficePrinterSettings"));
    let mut zip = zip::ZipArchive::new(Cursor::new(&output)).unwrap(); let mut actual = Vec::new(); zip.by_name("xl/printerSettings/printerSettings1.bin").unwrap().read_to_end(&mut actual).unwrap(); assert_eq!(actual,expected);
    assert!(text(&output,"xl/worksheets/_rels/sheet1.xml.rels").contains("printerSettings1.bin"));
    assert_eq!(payload(&output)["printSettings"]["settings"],model_from_print_import(&imported)["printSettings"]);
}
#[test]
fn an_external_printer_settings_relationship_is_rejected_before_native_source_application() {
    let bytes = with_printer_settings(&remove_source(&encode(&model())));
    let changed = edit_text(&bytes,"xl/worksheets/_rels/sheet1.xml.rels",|xml| xml.replace("Target=\"../printerSettings/original.bin\"","Target=\"https://example.test/printer.bin\" TargetMode=\"External\""));
    assert!(crate::parser::parse_office_bytes(&changed,"external-printer.xlsx").is_err());
}
#[test]
fn untouched_unknown_native_print_attributes_and_page_variant_headers_survive_reexport() {
    let bytes = edit_text(&remove_source(&encode(&model())),"xl/worksheets/sheet1.xml",|xml| xml.replace("<pageSetup ","<pageSetup horizontalDpi=\"600\" ")
        .replace("differentOddEven=\"0\"","differentOddEven=\"1\"").replace("</headerFooter>","<evenHeader>&amp;C&amp;BAlternate</evenHeader></headerFooter>"));
    let output = encode(&model_from_print_import(&payload(&bytes))); let native = text(&output,"xl/worksheets/sheet1.xml");
    assert!(native.contains("horizontalDpi=\"600\"")); assert!(native.contains("differentOddEven=\"1\"")); assert!(native.contains("Alternate"));
    assert!(payload(&output)["printSettings"]["sheets"][0]["unresolved"].as_array().unwrap().iter().any(|code| code == "SHEET_PRINT_NATIVE_PAGE_VARIANT_HEADER"));
}
#[test]
fn native_header_vml_and_actual_image_bytes_survive_reexport_with_live_opc_relationships() {
    let imported = payload(&with_header_picture(&remove_source(&encode(&model())))); let source = &imported["printSettings"]["sheets"][0]["native"]["headerFooterDrawing"];
    assert!(source["drawingXml"].as_str().unwrap().contains("Header logo")); assert_eq!(source["images"][0]["contentType"],"image/png");
    let output = encode(&model_from_print_import(&imported)); let sheet = xml::parse(&text(&output,"xl/worksheets/sheet1.xml")).unwrap();
    assert_eq!(sheet.child("legacyDrawingHF").unwrap().attribute_ns(contract::REL_NAMESPACE,"id"),Some("rIdOfficeHeaderFooter"));
    assert!(text(&output,"xl/drawings/officeHeaderFooter1.vml").contains("Header logo"));
    assert!(text(&output,"xl/drawings/_rels/officeHeaderFooter1.vml.rels").contains("../media/officeHeaderFooter1_1.png"));
    assert_eq!(payload(&output)["printSettings"]["sheets"][0]["native"]["headerFooterDrawing"]["images"][0]["dataBase64"],source["images"][0]["dataBase64"]);
}
#[test]
fn external_native_header_picture_relationships_are_retained_without_fetching_them() {
    let bytes = with_header_picture(&remove_source(&encode(&model())));
    let bytes = edit_text(&bytes,"xl/drawings/_rels/originalHeader.vml.rels",|xml| xml.replace("Target=\"../media/headerOriginal.png\"","Target=\"https://example.test/logo.png\" TargetMode=\"External\""));
    let imported = payload(&bytes); assert_eq!(imported["printSettings"]["sheets"][0]["native"]["headerFooterDrawing"]["images"][0]["externalTarget"],"https://example.test/logo.png");
    let output = encode(&model_from_print_import(&imported)); let relations = text(&output,"xl/drawings/_rels/officeHeaderFooter1.vml.rels"); assert!(relations.contains("https://example.test/logo.png")); assert!(relations.contains("TargetMode=\"External\""));
}
#[test]
fn native_header_drawing_requires_every_referenced_image_relationship() {
    let bytes = with_header_picture(&remove_source(&encode(&model())));
    let bytes = edit_text(&bytes,"xl/drawings/originalHeader.vml",|xml| xml.replace("imageOriginal","imageMissing"));
    assert!(crate::parser::parse_office_bytes(&bytes,"missing-header-image.xlsx").is_err());
}
#[test]
fn drawingml_header_slots_and_images_survive_native_reexport_separately_from_grid_drawings() {
    let imported = payload(&with_header_drawingml(&remove_source(&encode(&model()))));
    let native = &imported["printSettings"]["sheets"][0]["native"];
    assert!(native["headerFooterDrawingml"]["drawingXml"].as_str().unwrap().contains("Header drawing"));
    assert!(native.get("headerFooterDrawing").is_none());
    let bytes = encode(&model_from_print_import(&imported)); let worksheet = xml::parse(&text(&bytes,"xl/worksheets/sheet1.xml")).unwrap();
    let owner = worksheet.child("drawingHF").unwrap(); assert_eq!(owner.attribute_ns("","lho"),Some("1")); assert_eq!(owner.attribute_ns("","lhf"),Some("1"));
    assert_eq!(owner.attribute_ns(contract::REL_NAMESPACE,"id"),Some("rIdOfficeHeaderFooterDrawingML"));
    assert!(text(&bytes,"xl/drawings/officeHeaderFooter1DrawingML.xml").contains("Header drawing"));
    assert!(text(&bytes,"xl/drawings/_rels/officeHeaderFooter1DrawingML.xml.rels").contains("officeHeaderFooter1DrawingML_1.png"));
    assert_eq!(payload(&bytes)["printSettings"]["sheets"][0]["native"]["headerFooterDrawingml"]["images"][0]["dataBase64"],native["headerFooterDrawingml"]["images"][0]["dataBase64"]);
}

#[path = "sheet_print_header_font_tests.rs"]
mod header_font_tests;

#[test]
fn error_display_survives_native_reopen_and_independent_replacement() {
    for mode in ["blank", "dash", "NA", "displayed"] {
        let mut book = model();
        book["printSettings"]["sheets"]["data"]["printErrors"] = json!(mode);
        let native = remove_source(&encode(&book));
        let imported = payload(&native);
        let sheet = &imported["printSettings"]["sheets"][0];
        assert_eq!(sheet["baseline"]["printErrors"], mode, "native error mode");
        let id = sheet["id"].as_str().expect("imported print sheet key");
        let mut edited = model_from_print_import(&imported);
        edited["printSettings"]["sheets"][id]["printErrors"] = json!("displayed");
        let saved = remove_source(&encode(&edited));
        let xml = text(&saved, "xl/worksheets/sheet1.xml");
        assert!(xml.contains("errors=\"displayed\""), "explicit reset for {mode}");
        let reopened = payload(&saved);
        let settings = &reopened["printSettings"]["sheets"][0]["baseline"];
        assert_eq!(settings["printErrors"], "displayed", "native reset result");
        assert_eq!(settings["firstPageNumber"].as_f64(), Some(3.0), "retain page number");
    }
}

#[test]
fn invalid_print_error_setting_does_not_reach_the_writer() {
    let bad = json!({"version": 1, "sheets": {"data": {"printErrors": "error"}}});
    assert!(contract::normalize(bad).is_err(), "reject unknown error mode");
}

#[test]
fn printer_flags_can_be_reset_independently_without_a_sidecar() {
    for (flag, other) in [("blackAndWhite", "draft"), ("draft", "blackAndWhite")] {
        let mut book = model();
        book["printSettings"]["sheets"]["data"][flag] = json!(true);
        book["printSettings"]["sheets"]["data"][other] = json!(true);
        let original = payload(&remove_source(&encode(&book)));
        let sheet = &original["printSettings"]["sheets"][0];
        assert_eq!(sheet["baseline"][flag], true);
        let id = sheet["id"].as_str().expect("print projection sheet id");
        let mut edited = model_from_print_import(&original);
        edited["printSettings"]["sheets"][id][flag] = json!(false);
        let current = payload(&remove_source(&encode(&edited)));
        let output = &current["printSettings"]["sheets"][0]["baseline"];
        assert_eq!(output[flag], false);
        assert_eq!(output[other], true);
        let mut invalid = json!({"version":1,"sheets":{"data":{}}});
        invalid["sheets"]["data"][flag] = json!(1);
        assert!(contract::normalize(invalid).is_err());
    }
}


#[test]
fn native_comment_position_and_error_display_roundtrip_independently() {
    for mode in ["atEnd", "asDisplayed", "none"] {
        let mut book = model();
        let local = &mut book["printSettings"]["sheets"]["data"];
        local["cellComments"] = json!(mode);
        local["printErrors"] = json!("dash");
        let encoded = encode(&book);
        for source in [encoded.clone(), remove_source(&encoded)] {
            let original = payload(&source);
            let sheet = &original["printSettings"]["sheets"][0];
            assert_eq!(sheet["baseline"]["cellComments"], mode);
            assert_eq!(sheet["baseline"]["printErrors"], "dash");
            let id = sheet["id"].as_str().expect("sheet id");
            let mut edited = model_from_print_import(&original);
            edited["printSettings"]["sheets"][id]["cellComments"] = json!("none");
            let saved = remove_source(&encode(&edited));
            assert!(text(&saved, "xl/worksheets/sheet1.xml").contains("cellComments=\"none\""));
            let result = payload(&saved);
            let baseline = &result["printSettings"]["sheets"][0]["baseline"];
            assert_eq!(baseline["cellComments"], "none");
            assert_eq!(baseline["printErrors"], "dash");
        }
    }
    let invalid = json!({"version":1,"sheets":{"data":{"cellComments":"inline"}}});
    assert!(contract::normalize(invalid).is_err());
}

#[test]
fn custom_edits_preserve_native_sibling_portions_and_separate_first_and_even_pages() {
    let imported = payload(&native_header_layout_fixture());
    let mut book = model_from_print_import(&imported);
    let id = book["sheets"][0]["id"].as_str().unwrap().to_owned();
    let fields = &mut book["printSettings"]["sheets"][&id]["render"]["headerFooterSetting"];
    fields["topRight"] = json!("A & B @Page");
    fields["bottomCenter"] = json!("");
    let bytes = encode(&book);
    for source in [bytes.clone(), remove_source(&bytes)] {
        let reopened = payload(&source);
        let row = &reopened["printSettings"]["sheets"][0];
        let header = &row["nativeHeaderFooter"];
        assert_eq!(header["differentFirst"], true);
        assert_eq!(header["differentOddEven"], true);
        assert_eq!(header["sections"]["oddHeader"][0][0]["kind"], "picture");
        assert_eq!(header["sections"]["oddHeader"][1][0]["bold"], true);
        assert_eq!(header["sections"]["oddFooter"][1], json!([]));
        assert_eq!(header["sections"]["evenHeader"][2][0]["text"], "Even");
        assert_eq!(header["sections"]["firstHeader"][1][0]["text"], "First");
        assert_eq!(row["baseline"]["render"]["headerFooterSetting"]["topRight"], "A & B @Page");
        assert!(row["unresolved"].as_array().unwrap().iter().any(|item| item == "SHEET_PRINT_NATIVE_PAGE_VARIANT_HEADER"));
    }
}
