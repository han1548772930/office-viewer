//! Deferred real OPC/writer/parser contracts. No execution claim is made here.

use std::io::Cursor;

use office_io_common::conditional_format_xml::{self as xml, Element};
use serde_json::{Value, json};

const HOST: &str = "xl/chartsheets/sheet1.xml";

fn model() -> Value {
    let chart = |id: &str, title: &str, width: u32| {
        json!({
            "id":id,"sheetId":"page","type":"column","title":title,
            "categoryField":0,"valueFields":[1],
            "source":{"sheetId":"data","orientation":"columns",
                "range":{"startRow":0,"startCol":0,"endRow":2,"endCol":1}},
            "position":{"x":0,"y":0},"size":{"width":width,"height":300},
        })
    };
    json!({"kind":"workbook","name":"Native chart page","activeSheetId":"page",
        "sheets":[{"id":"page","name":"Report","cells":{},"zoom":1.25,
            "zoomToFit":true,"tabColor":"#336699","gridlinesColor":"#FF0000",
            "metadata":{"officeChartSheet":{"version":1,"primaryChartId":"old-primary",
                "zoomToFit":true}}},
            {"id":"data","name":"Data","cells":{"0:0":{"value":"Category"},
                "0:1":{"value":"Value"},"1:0":{"value":"A"},"1:1":{"value":10},
                "2:0":{"value":"B"},"2:1":{"value":20}}}],
        "charts":[chart("child","Secondary",160),chart("old-primary","Primary",800)]})
}

fn encode(model: &Value) -> Vec<u8> {
    office_writer::export_xlsx_bytes(&model.to_string())
        .unwrap()
        .0
}

fn payload(bytes: &[u8]) -> Value {
    serde_json::to_value(crate::parser::parse_office_bytes(bytes, "chart-sheet.xlsx").unwrap())
        .unwrap()["payload"]["data"]
        .clone()
}

fn text(bytes: &[u8], name: &str) -> String {
    use std::io::Read;
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut result = String::new();
    archive
        .by_name(name)
        .unwrap()
        .read_to_string(&mut result)
        .unwrap();
    result
}

fn rewrite(bytes: &[u8], mut edit: impl FnMut(String, Vec<u8>) -> (String, Vec<u8>)) -> Vec<u8> {
    use std::io::{Read, Write};
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default()
        .compression_method(zip::CompressionMethod::Deflated);
    for index in 0..archive.len() {
        let mut part = archive.by_index(index).unwrap();
        let name = part.name().unwrap().into_owned();
        let mut bytes = Vec::new();
        part.read_to_end(&mut bytes).unwrap();
        let (name, bytes) = edit(name, bytes);
        writer.start_file(name, options).unwrap();
        writer.write_all(&bytes).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

fn edit_xml(bytes: &[u8], path: &str, edit: impl Fn(&mut Element)) -> Vec<u8> {
    rewrite(bytes, |name, bytes| {
        let bytes = if name == path {
            let mut root = xml::parse(&String::from_utf8(bytes).unwrap()).unwrap();
            edit(&mut root);
            root.render().into_bytes()
        } else {
            bytes
        };
        (name, bytes)
    })
}

#[test]
fn exports_a_typed_native_host_with_primary_first_and_an_unchanged_grid_source() {
    let bytes = encode(&model());
    let archive = zip::ZipArchive::new(Cursor::new(&bytes)).unwrap();
    assert!(
        !archive
            .file_names()
            .any(|name| name.unwrap() == "xl/worksheets/sheet1.xml"),
        "a chart-sheet host must not also masquerade as a grid worksheet"
    );
    let host = xml::parse(&text(&bytes, HOST)).unwrap();
    assert!(
        host.is_main("chartsheet"),
        "the host must contain a genuine chartsheet root"
    );
    assert!(
        host.child("sheetData").is_none(),
        "grid cells belong to the retained source sheet"
    );
    let view = host
        .child("sheetViews")
        .unwrap()
        .child("sheetView")
        .unwrap();
    assert_eq!(view.attribute_ns("", "zoomScale"), Some("125"));
    assert_eq!(view.attribute_ns("", "zoomToFit"), Some("1"));
    let workbook_rels = text(&bytes, "xl/_rels/workbook.xml.rels");
    assert!(
        workbook_rels.contains("/chartsheet\""),
        "native chart-sheet relationship is required"
    );
    assert!(
        text(&bytes, "[Content_Types].xml").contains("spreadsheetml.chartsheet+xml"),
        "the host needs the chart-sheet MIME type"
    );
    let drawing = xml::parse(&text(&bytes, "xl/drawings/drawing1.xml")).unwrap();
    let references = crate::sheet_chart_source::chart_references(&drawing).unwrap();
    assert_eq!(references[0].relationship_id, "rIdChart1");
    let drawing_rels = text(&bytes, "xl/drawings/_rels/drawing1.xml.rels");
    assert!(
        drawing_rels.contains("Id=\"rIdChart1\""),
        "primary relationship must exist"
    );
    let imported = payload(&bytes);
    assert_eq!(imported["sheets"][0]["isWorksheet"], false);
    assert_eq!(imported["sheets"][0]["chartSheet"]["primaryChartIndex"], 0);
    assert_eq!(imported["sheets"][0]["charts"][0]["title"], "Primary");
    assert_eq!(imported["sheets"][0]["charts"][1]["title"], "Secondary");
    assert_eq!(imported["sheets"][1]["cells"].as_array().unwrap().len(), 6);
    assert_eq!(imported["activeSheet"], 0);
}

#[test]
fn native_reordering_zoom_fit_visibility_and_tab_color_take_precedence() {
    let bytes = edit_xml(&encode(&model()), "xl/workbook.xml", |root| {
        root.children
            .iter_mut()
            .find(|node| node.is_main("sheets"))
            .unwrap()
            .children
            .reverse();
        let sheets = root
            .children
            .iter_mut()
            .find(|node| node.is_main("sheets"))
            .unwrap();
        sheets.children[1].set_attr("state", "veryHidden");
        root.children
            .iter_mut()
            .find(|node| node.is_main("bookViews"))
            .unwrap()
            .children[0]
            .set_attr("activeTab", "1");
    });
    let bytes = edit_xml(&bytes, HOST, |root| {
        let view = &mut root
            .children
            .iter_mut()
            .find(|node| node.is_main("sheetViews"))
            .unwrap()
            .children[0];
        view.set_attr("zoomScale", "85");
        view.set_attr("zoomToFit", "0");
        let color = &mut root
            .children
            .iter_mut()
            .find(|node| node.is_main("sheetPr"))
            .unwrap()
            .children[0];
        color.set_attr("rgb", "FFAA5500");
    });
    let imported = payload(&bytes);
    assert_eq!(imported["sheets"][0]["name"], "Data");
    assert_eq!(imported["sheets"][1]["name"], "Report");
    assert_eq!(imported["sheets"][1]["visible"], "veryhidden");
    assert_eq!(imported["sheets"][1]["zoom"], 85);
    assert_eq!(imported["sheets"][1]["chartSheet"]["zoomToFit"], false);
    assert_eq!(imported["sheets"][1]["tabColor"], "#AA5500");
    assert_eq!(imported["activeSheet"], 1);
}

#[test]
fn relocated_chart_sheet_parts_are_found_through_actual_opc_relationships() {
    let bytes = rewrite(&encode(&model()), |mut name, bytes| {
        let bytes = if matches!(
            name.as_str(),
            "[Content_Types].xml" | "xl/_rels/workbook.xml.rels"
        ) {
            String::from_utf8(bytes)
                .unwrap()
                .replace("chartsheets/sheet1.xml", "pages/report.xml")
                .into_bytes()
        } else {
            bytes
        };
        name = match name.as_str() {
            HOST => "xl/pages/report.xml".into(),
            "xl/chartsheets/_rels/sheet1.xml.rels" => "xl/pages/_rels/report.xml.rels".into(),
            _ => name,
        };
        (name, bytes)
    });
    let imported = payload(&bytes);
    assert_eq!(imported["sheets"][0]["charts"][0]["title"], "Primary");
    assert_eq!(imported["sheets"][0]["chartSheet"]["primaryChartIndex"], 0);
}

#[test]
fn chart_sheet_print_uses_legal_native_nodes_and_keeps_exact_author_settings_and_printer_bytes() {
    use office_io_common::sheet_print as print;
    let printer_bytes = b"chart-page printer DEVMODE\0\x01\xff";
    let mut native = print::NativePrint::empty();
    native.nodes.insert(
        "pageSetup".into(),
        format!(
            "<pageSetup xmlns=\"{}\" xmlns:r=\"{}\" r:id=\"originalPrinter\"/>",
            xml::MAIN_NAMESPACE,
            print::REL_NAMESPACE,
        ),
    );
    native.printer_settings = Some(print::PrinterSettings {
        relationship_id: "originalPrinter".into(),
        data_base64: office_io_common::document_custom_xml::encode_resource(printer_bytes),
        fingerprint: office_io_common::sheet_watermark::media_fingerprint(printer_bytes),
    });
    let mut value = model();
    value["sheets"][0]["metadata"]["printOfficeSource"] = json!({"native":native});
    let author = print::normalize(json!({"version":1,
        "layout":{"direction":"Landscape","scale":"FitWidth"},
        "render":{"isCustomHeaderFooter":true,"headerFooterSetting":{"topLeft":"Chart & Page",
            "topCenter":"","topRight":"","bottomLeft":"","bottomCenter":"","bottomRight":""}},
        "sheets":{"page":{"rowBreaks":[4],"repeatRows":{"start":0,"end":1}}}}))
    .unwrap();
    value["printSettings"] = author.clone();
    let bytes = encode(&value);
    let host = xml::parse(&text(&bytes, HOST)).unwrap();
    for name in ["printOptions", "rowBreaks", "colBreaks"] {
        assert!(
            host.child(name).is_none(),
            "{name} is not a legal chart-sheet node"
        );
    }
    assert!(
        host.child("sheetPr")
            .unwrap()
            .child("pageSetUpPr")
            .is_none(),
        "worksheet setup properties cannot leak into chartsheet properties"
    );
    let setup = host.child("pageSetup").unwrap();
    assert_eq!(setup.attribute_ns("", "orientation"), Some("landscape"));
    assert!(
        setup.attribute_ns("", "fitToWidth").is_none(),
        "chart-sheet page setup has no worksheet fit-width attribute"
    );
    let rels = text(&bytes, "xl/chartsheets/_rels/sheet1.xml.rels");
    assert!(
        rels.contains("printerSettings1.bin"),
        "printer resource must belong to the chart sheet"
    );
    let imported = payload(&bytes);
    assert_eq!(imported["printSettings"]["settings"], author);
    let rows = imported["printSettings"]["sheets"].as_array().unwrap();
    let page = rows
        .iter()
        .find(|row| row["sheetName"] == "Report")
        .unwrap();
    assert_eq!(
        office_io_common::document_custom_xml::decode_resource(
            page["native"]["printerSettings"]["dataBase64"]
                .as_str()
                .unwrap()
        )
        .unwrap(),
        printer_bytes
    );
}

#[test]
fn chart_sheet_pictures_backgrounds_and_group_members_share_the_native_drawing() {
    let mut value = model();
    let frame = json!({"width":120,"height":80,
        "matrix":{"a":1,"b":0,"c":0,"d":1,"e":32,"f":48}});
    let resource = json!({"id":"media","mimeType":"image/png","source":concat!(
        "data:image/png;base64,",
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==")});
    value["sheets"][0]["images"] = json!([{"id":"picture","resource":resource,"anchorType":"2",
        "size":{"width":24,"height":16},"absolutePosition":{"left":20,"top":40}}]);
    value["sheets"][0]["backgroundImage"] = json!({"resource":resource,"scaleX":1,"scaleY":1});
    value["sheets"][0]["shapes"] = json!([{"id":"shape","sheetId":"page","geometry":frame,
        "source":{"kind":"preset","preset":"roundRect"},
        "shapeData":{"version":1,"text":{"text":"Editable"}}}]);
    value["sheets"][0]["drawingState"] = json!({"version":1,"revision":2,
        "rootOrder":[{"kind":"group","id":"group"},{"kind":"chart","id":"child"},
            {"kind":"chart","id":"old-primary"}],"groups":[{"id":"group","frame":frame,
            "members":[{"kind":"image","id":"picture"},{"kind":"shape","id":"shape"}]}]});
    let bytes = encode(&value);
    let drawing = xml::parse(&text(&bytes, "xl/drawings/drawing1.xml")).unwrap();
    assert_eq!(drawing.descendants("grpSp").len(), 1);
    let host = xml::parse(&text(&bytes, HOST)).unwrap();
    assert!(
        host.child("picture").is_some(),
        "native chart-sheet background must retain its media"
    );
    let imported = payload(&bytes);
    let page = &imported["sheets"][0];
    assert_eq!(page["charts"][0]["title"], "Primary");
    assert_eq!(page["images"].as_array().unwrap().len(), 1);
    assert_eq!(page["shapes"].as_array().unwrap().len(), 1);
    assert!(
        page["backgroundImage"]["resource"]["source"].is_string(),
        "background bytes must survive"
    );
    assert_eq!(page["drawingState"]["groups"].as_array().unwrap().len(), 1);
}

#[test]
fn native_chart_sheet_properties_views_and_protection_are_retained_for_reexport() {
    let mut value = model();
    let descriptor = &mut value["sheets"][0]["metadata"]["officeChartSheet"];
    descriptor["nativeProperties"] = json!(format!(
        "<sheetPr xmlns=\"{}\" codeName=\"ChartPage\" published=\"0\"/>",
        xml::MAIN_NAMESPACE
    ));
    descriptor["nativeViews"] = json!(format!(
        "<sheetViews xmlns=\"{}\"><sheetView workbookViewId=\"0\" zoomScaleNormal=\"110\"/></sheetViews>",
        xml::MAIN_NAMESPACE
    ));
    descriptor["nativeProtection"] = json!(format!(
        "<sheetProtection xmlns=\"{}\" content=\"1\" objects=\"1\" password=\"ABCD\"/>",
        xml::MAIN_NAMESPACE
    ));
    let imported = payload(&encode(&value));
    let native = &imported["sheets"][0]["chartSheet"];
    assert_eq!(native["nativeProtected"], true);
    let properties = xml::parse(native["nativeProperties"].as_str().unwrap()).unwrap();
    assert_eq!(properties.attribute_ns("", "codeName"), Some("ChartPage"));
    let views = xml::parse(native["nativeViews"].as_str().unwrap()).unwrap();
    assert_eq!(
        views.children[0].attribute_ns("", "zoomScaleNormal"),
        Some("110")
    );
    let protection = xml::parse(native["nativeProtection"].as_str().unwrap()).unwrap();
    assert_eq!(protection.attribute_ns("", "password"), Some("ABCD"));
    for key in ["nativeProperties", "nativeViews", "nativeProtection"] {
        value["sheets"][0]["metadata"]["officeChartSheet"][key] = native[key].clone();
    }
    let reopened = payload(&encode(&value));
    assert_eq!(
        reopened["sheets"][0]["chartSheet"]["nativeProtection"],
        native["nativeProtection"]
    );
}

#[test]
fn native_custom_views_extensions_and_their_transitive_resource_bytes_rebind_on_reexport() {
    use office_io_common::document_custom_xml as opc;
    use office_io_common::document_drawing_package as native;
    let mut value = model();
    let binary = b"opaque chart-sheet extension\0\xff";
    let source = native::Package {
        version: 1,
        owner_part: "xl/chartsheets/original.xml".into(),
        relationships: vec![native::Relationship {
            id: "customState".into(),
            kind: "urn:sample:chart-page-state".into(),
            target: "../customData/state.xml".into(),
            external: false,
        }],
        parts: vec![
            native::Part {
                part_name: "xl/customData/state.xml".into(),
                content_type: "application/xml".into(),
                data_base64: opc::encode_resource(
                    b"<state xmlns=\"urn:sample\" value=\"current\"/>",
                ),
                relationships: vec![native::Relationship {
                    id: "opaqueBytes".into(),
                    kind: "urn:sample:binary".into(),
                    target: "state.bin".into(),
                    external: false,
                }],
            },
            native::Part {
                part_name: "xl/customData/state.bin".into(),
                content_type: "application/octet-stream".into(),
                data_base64: opc::encode_resource(binary),
                relationships: Vec::new(),
            },
        ],
    };
    value["sheets"][0]["metadata"]["officeChartSheet"]["nativeExtras"] = json!({"version":1,
        "xml":format!("<s:chartsheet xmlns:s=\"{}\" xmlns:r=\"{}\" xmlns:v=\"urn:sample\"><s:customSheetViews><s:customSheetView guid=\"{{00000000-0000-0000-0000-000000000001}}\" scale=\"80\"/></s:customSheetViews><s:extLst><s:ext uri=\"urn:sample\"><v:state r:id=\"customState\"/></s:ext></s:extLst></s:chartsheet>",
            xml::MAIN_NAMESPACE,native::REL_NS),"package":source});
    let first = payload(&encode(&value));
    let extra = &first["sheets"][0]["chartSheet"]["nativeExtras"];
    let root = xml::parse(extra["xml"].as_str().unwrap()).unwrap();
    assert_eq!(
        root.child("customSheetViews").unwrap().children[0].attribute_ns("", "scale"),
        Some("80")
    );
    assert_eq!(root.descendants("state").len(), 1);
    let package: native::Package = serde_json::from_value(extra["package"].clone()).unwrap();
    package.validate().unwrap();
    assert_eq!(package.parts.len(), 2);
    assert!(
        package
            .parts
            .iter()
            .any(|part| native::decode(&part.data_base64).unwrap() == binary),
        "unknown child parts must retain their exact current bytes"
    );
    value["sheets"][0]["metadata"]["officeChartSheet"]["nativeExtras"] = extra.clone();
    let second = payload(&encode(&value));
    let package: native::Package = serde_json::from_value(
        second["sheets"][0]["chartSheet"]["nativeExtras"]["package"].clone(),
    )
    .unwrap();
    package.validate().unwrap();
    assert!(
        package
            .parts
            .iter()
            .any(|part| native::decode(&part.data_base64).unwrap() == binary),
        "rebinding a retained closure must not orphan or alter opaque extension data"
    );
}

#[test]
fn invalid_chart_hosts_refuse_data_loss_and_missing_primary_instead_of_exporting_empty_grids() {
    for patch in [
        json!({"cells":{"0:0":{"value":"Do not lose"}}}),
        json!({"mergedRanges":[{"startRow":0,"startCol":0,"endRow":1,"endCol":1}]}),
        json!({"metadata":{"officeChartSheet":{"version":1,"primaryChartId":"missing"}}}),
    ] {
        let mut value = model();
        value["sheets"][0]
            .as_object_mut()
            .unwrap()
            .extend(patch.as_object().unwrap().clone());
        let error = office_writer::export_xlsx_bytes(&value.to_string()).unwrap_err();
        assert!(
            error.message.contains("CHART_SHEET_INVALID"),
            "unexpected failure: {}",
            error.message
        );
    }
    let bytes = edit_xml(&encode(&model()), HOST, |root| {
        root.replace_children(|node| node.is_main("drawing"), Vec::new());
    });
    assert!(
        crate::parser::parse_office_bytes(&bytes, "missing-primary.xlsx").is_err(),
        "a native chart-sheet host without its primary drawing cannot become a blank grid"
    );
}
