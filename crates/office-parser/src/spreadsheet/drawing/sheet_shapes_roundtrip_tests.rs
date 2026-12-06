//! Deferred real XLSX ZIP/writer/parser contracts. Run during unified validation.
use office_io_common::sheet_shape as contract;
use serde_json::{Value, json};
use std::io::{Cursor, Read, Write};
fn model() -> Value {
    json!({"kind":"workbook","id":"book","name":"Shapes","sheets":[{"id":"s","name":"Data","cells":{"A1":{"value":"Native shapes"}},"shapes":[{"id":"shape-a","sheetId":"s","name":"中文😀","geometry":{"width":120,"height":80,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":32,"f":48}},"source":{"kind":"preset","preset":"roundRect","adjustments":{"adj":12500}},"shapeData":{"version":1,"fill":{"kind":"solid","color":"rgba(255,0,0,0.4)"},"text":{"text":"中文 & 😀","fontSize":16}}}]}]})
}
fn encode(model: &Value) -> Vec<u8> {
    office_writer::export_xlsx_bytes(&model.to_string())
        .unwrap()
        .0
}
fn payload(bytes: &[u8]) -> Value {
    serde_json::to_value(crate::parser::parse_office_bytes(bytes, "shapes.xlsx").unwrap()).unwrap()
        ["payload"]["data"]
        .clone()
}
fn text(bytes: &[u8], path: &str) -> String {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut text = String::new();
    archive
        .by_name(path)
        .unwrap()
        .read_to_string(&mut text)
        .unwrap();
    text
}
fn rewrite(
    bytes: &[u8],
    mut edit: impl FnMut(String, Vec<u8>) -> Option<(String, Vec<u8>)>,
) -> Vec<u8> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default()
        .compression_method(zip::CompressionMethod::Deflated);
    for index in 0..archive.len() {
        let mut part = archive.by_index(index).unwrap();
        let name = part.name().unwrap().into_owned();
        let mut bytes = Vec::new();
        part.read_to_end(&mut bytes).unwrap();
        if let Some((name, bytes)) = edit(name, bytes) {
            writer.start_file(name, options).unwrap();
            writer.write_all(&bytes).unwrap();
        }
    }
    writer.finish().unwrap().into_inner()
}
fn edit_text(bytes: &[u8], path: &str, edit: impl Fn(String) -> String) -> Vec<u8> {
    rewrite(bytes, |name, bytes| {
        let bytes = if name == path {
            edit(String::from_utf8(bytes).unwrap()).into_bytes()
        } else {
            bytes
        };
        Some((name, bytes))
    })
}
fn remove_source(bytes: &[u8]) -> Vec<u8> {
    let bytes = rewrite(bytes, |name, bytes| {
        (name != contract::SOURCE_PART).then_some((name, bytes))
    });
    edit_text(&bytes, "xl/_rels/workbook.xml.rels", |source| {
        let mut root = office_io_common::conditional_format_xml::parse(&source).unwrap();
        root.replace_children(
            |n| n.attribute_ns("", "Id") == Some("rIdOfficeSheetShapes"),
            Vec::new(),
        );
        root.render()
    })
}

#[test]
fn sheet_ink_reopens_from_native_opc_and_resizes_as_drawingml() {
    use office_io_common::document_custom_xml;
    use office_io_common::{
        conditional_format_xml::parse,
        document_drawing_package::{Package, Part, Relationship},
    };

    let anchor = parse(r#"<xdr:absoluteAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
        xmlns:xdr14="http://schemas.microsoft.com/office/excel/2010/spreadsheetDrawing"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <xdr:pos x="304800" y="457200"/><xdr:ext cx="1143000" cy="762000"/>
        <xdr:contentPart r:id="rIdInk"><xdr14:nvContentPartPr><xdr14:cNvPr id="67" name="Ink"/></xdr14:nvContentPartPr></xdr:contentPart>
        <xdr:clientData/></xdr:absoluteAnchor>"#).unwrap();
    let ink = r##"<ink xmlns="http://www.w3.org/2003/InkML"><definitions><brush xml:id="red">
        <brushProperty name="color" value="#DD0000"/><brushProperty name="width" value=".053" units="cm"/>
        </brush></definitions><trace brushRef="#red">11 12, '10'15, "1"-3</trace></ink>"##;
    let package = Package {
        version: 1,
        owner_part: "xl/drawings/drawing1.xml".into(),
        relationships: vec![Relationship {
            id: "rIdInk".into(),
            kind: format!("{}/customXml", contract::REL_NS),
            target: "../ink/ink1.xml".into(),
            external: false,
        }],
        parts: vec![Part {
            part_name: "xl/ink/ink1.xml".into(),
            content_type: "application/inkml+xml".into(),
            data_base64: document_custom_xml::encode_resource(ink.as_bytes()),
            relationships: Vec::new(),
        }],
    };
    let shape =
        crate::office_ink::project_sheet(&anchor, &package, 67, "s", "shape-a".into(), None)
            .unwrap()
            .unwrap();
    let mut workbook = model();
    workbook["sheets"][0]["shapes"] = json!([shape]);
    let encoded = encode(&workbook);
    let drawing = text(&encoded, "xl/drawings/drawing1.xml");
    assert!(drawing.contains("contentPart"));
    let imported = payload(&encoded);
    let stroke = &imported["sheets"][0]["shapes"][0];
    assert_eq!(
        stroke["source"]["geometry"]["guides"][0]["name"],
        "OfficeStudioFreehand"
    );
    assert_eq!(stroke["shapeData"]["stroke"]["fill"]["color"], "#DD0000");
    assert_eq!(
        stroke["metadata"]["officeSheetInkSource"]["package"]["parts"][0]["dataBase64"],
        document_custom_xml::encode_resource(ink.as_bytes())
    );
    workbook["sheets"][0]["shapes"][0]["geometry"]["width"] = json!(180.0);
    let edited = encode(&workbook);
    let drawing = text(&edited, "xl/drawings/drawing1.xml");
    assert!(drawing.contains("custGeom"));
    assert!(!drawing.contains("contentPart"));
    assert_eq!(
        payload(&edited)["sheets"][0]["shapes"][0]["geometry"]["width"],
        180.0
    );

    let mixed_ink = r##"<ink xmlns="http://www.w3.org/2003/InkML"><definitions>
        <brush xml:id="red"><brushProperty name="color" value="#DD0000"/></brush>
        <brush xml:id="marker"><brushProperty name="color" value="#00AA66"/>
            <brushProperty name="width" value="3" units="mm"/>
            <brushProperty name="transparency" value="128"/>
            <brushProperty name="tip" value="rectangle"/></brush>
        </definitions><traceGroup brushRef="#red"><trace>1 2, 21 12</trace>
            <trace brushRef="#marker">5 9, 15 22</trace><trace>9 10, 19 23</trace>
        </traceGroup></ink>"##;
    let mut package = package;
    package.parts[0].data_base64 = document_custom_xml::encode_resource(mixed_ink.as_bytes());
    let shape =
        crate::office_ink::project_sheet(&anchor, &package, 67, "s", "shape-a".into(), None)
            .expect("project mixed brush ink")
            .expect("supported content part");
    let style = shape.shape_data.as_ref().expect("stroke paint");
    assert_eq!(style["pathStrokes"][0]["fill"]["color"], "#DD0000");
    assert_eq!(style["pathStrokes"][1]["fill"]["color"], "#00AA66");
    assert_eq!(style["pathStrokes"][1]["cap"], "square");
    assert_eq!(style["pathStrokes"][2]["fill"]["color"], "#DD0000");
    workbook["sheets"][0]["shapes"] = json!([shape]);
    let encoded = encode(&workbook);
    assert!(
        text(&encoded, "xl/drawings/drawing1.xml").contains("contentPart"),
        "untouched ink keeps its InkML asset"
    );
    workbook["sheets"][0]["shapes"][0]["geometry"]["width"] = json!(190.0);
    let encoded = encode(&workbook);
    let drawing = text(&encoded, "xl/drawings/drawing1.xml");
    assert!(
        drawing.contains("grpSp") && drawing.contains("DD0000") && drawing.contains("00AA66"),
        "edited InkML exports separately styled editable DrawingML strokes"
    );
    let reopened = payload(&encoded);
    assert_eq!(
        reopened["sheets"][0]["shapes"][0]["shapeData"],
        workbook["sheets"][0]["shapes"][0]["shapeData"],
        "reopening our native projection restores the layered author shape"
    );
}
fn grouped_model() -> Value {
    let mut model = model();
    let mut second = model["sheets"][0]["shapes"][0].clone();
    second["id"] = json!("shape-b");
    second["geometry"]["matrix"]["e"] = json!(220);
    model["sheets"][0]["shapes"]
        .as_array_mut()
        .unwrap()
        .push(second);
    let frame = json!({"width":340,"height":120,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":32,"f":48}});
    model["sheets"][0]["drawingState"] = json!({"version":1,"revision":4,"rootOrder":[{"kind":"group","id":"outer"}],"groups":[{"id":"inner","members":[{"kind":"shape","id":"shape-a"}],"frame":frame},{"id":"outer","members":[{"kind":"group","id":"inner"},{"kind":"shape","id":"shape-b"}],"frame":frame}]});
    model
}

#[test]
fn sheet_group_ink_prefers_its_native_ink_choice_and_keeps_the_fallback() {
    use office_io_common::conditional_format_xml::parse;
    use office_io_common::document_custom_xml;
    use office_io_common::document_drawing_package::{Package, Part, Relationship};

    let wrapper = parse(r#"<mc:AlternateContent
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
        xmlns:xdr14="http://schemas.microsoft.com/office/excel/2010/spreadsheetDrawing"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <mc:Choice Requires="xdr14"><xdr14:contentPart r:id="rIdInk">
            <xdr14:nvContentPartPr><xdr14:cNvPr id="67" name="Native ink"/></xdr14:nvContentPartPr>
            <xdr14:xfrm><a:off x="304800" y="457200"/><a:ext cx="1143000" cy="762000"/></xdr14:xfrm>
        </xdr14:contentPart></mc:Choice>
        <mc:Fallback><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="67" name="Fallback"/><xdr:cNvSpPr/></xdr:nvSpPr>
            <xdr:spPr><a:xfrm><a:off x="304800" y="457200"/><a:ext cx="1143000" cy="762000"/></a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></mc:Fallback>
        </mc:AlternateContent>"#).expect("parse original group member");
    let ink = r##"<ink xmlns="http://www.w3.org/2003/InkML"><definitions><brush xml:id="pen">
        <brushProperty name="color" value="#217D4A"/></brush></definitions>
        <trace brushRef="#pen">0 0, 50 100</trace></ink>"##;
    let package = Package {
        version: 1,
        owner_part: "xl/drawings/drawing1.xml".into(),
        relationships: vec![Relationship {
            id: "rIdInk".into(),
            kind: format!("{}/customXml", contract::REL_NS),
            target: "../ink/ink1.xml".into(),
            external: false,
        }],
        parts: vec![Part {
            part_name: "xl/ink/ink1.xml".into(),
            content_type: "application/inkml+xml".into(),
            data_base64: document_custom_xml::encode_resource(ink.as_bytes()),
            relationships: Vec::new(),
        }],
    };
    let part = contract::native::grouped_ink_part(&wrapper).expect("locate the active ink member");
    let (_, mut shape) =
        crate::office_ink::project_group_member(&wrapper, part, &package, "shape-a".into())
            .expect("decode an embedded trace")
            .expect("project supported ink");
    shape.sheet_id = Some("s".into());
    let baseline = contract::semantic(&shape).expect("record projected shape");
    shape.metadata.as_mut().expect("retain native ink")["officeGroupedInkSource"]["baseline"] =
        baseline;
    let mut model = grouped_model();
    model["sheets"][0]["shapes"][0] = json!(shape);
    let encoded = encode(&model);
    let drawing = text(&encoded, "xl/drawings/drawing1.xml");
    assert!(
        drawing.contains("contentPart") && drawing.contains("Fallback"),
        "native grouped ink must keep both the InkML relationship and Office fallback"
    );

    let reopened = payload(&remove_source(&encoded));
    let sheet = &reopened["sheets"][0];
    let shapes = sheet["shapes"]
        .as_array()
        .expect("restore native group shapes");
    let ink = shapes
        .iter()
        .find(|shape| shape["name"] == "Native ink")
        .expect("find editable ink");
    assert_eq!(ink["shapeData"]["stroke"]["fill"]["color"], "#217D4A");
    assert_eq!(ink["geometry"]["matrix"]["e"], 32.0);
    assert_eq!(ink["geometry"]["matrix"]["f"], 48.0);
    assert_eq!(
        sheet["drawingState"]["groups"]
            .as_array()
            .expect("restore nested groups")
            .len(),
        2
    );
}
fn smart_art_model() -> Value {
    let mut model = model();
    let text_a = json!({"text":"Child A"});
    let text_b = json!({"text":"Child B"});
    let child = |id: &str, name: &str, x: f64| json!({"id":id,"sheetId":"s","name":name,"source":{"kind":"preset","preset":"roundRect"},"geometry":{"width":100,"height":80,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":x,"f":30}},"shapeData":{"version":1,"fill":{"kind":"solid","color":"#00AAFF"},"text":{"text":name}}});
    let mut author = child("smart", "SmartArt", 20.0);
    author["geometry"]["width"] = json!(300);
    author["geometry"]["height"] = json!(150);
    author["shapeData"] = json!({"version":1,"smartArt":{"version":1,"viewport":{"width":300,"height":150},"layout":{"id":"basic-process","category":"process"},"direction":"ltr","rootNodeIds":["a","b"],"nodes":{"a":{"id":"a","childIds":[],"role":"node","text":text_a},"b":{"id":"b","childIds":[],"role":"node","text":text_b}},"presentationOrder":["pa","pb"],"presentationShapes":{"pa":{"id":"pa","role":"node","dataNodeIds":["a"],"source":{"preset":"roundRect"},"geometry":{"left":0,"top":0,"width":100,"height":80},"data":{"version":1,"text":text_a}},"pb":{"id":"pb","role":"node","dataNodeIds":["b"],"source":{"preset":"roundRect"},"geometry":{"left":160,"top":0,"width":100,"height":80},"data":{"version":1,"text":text_b}}}}});
    let layout = office_io_common::smart_art_instructions::parse(r#"<dgm:layoutDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" uniqueId="basic-process"><dgm:catLst><dgm:cat type="process" pri="0"/></dgm:catLst><dgm:layoutNode name="root"><dgm:alg type="lin"/><dgm:forEach axis="ch" ptType="node"><dgm:layoutNode name="node"><dgm:shape type="roundRect"/><dgm:alg type="tx"/></dgm:layoutNode></dgm:forEach></dgm:layoutNode></dgm:layoutDef>"#).unwrap();
    author["shapeData"]["smartArt"]["definitions"] =
        json!({"layout": office_io_common::smart_art_instructions::value(&layout).unwrap()});
    author["officeSmartArtShapes"] = json!([
        child("smart/pa", "Child A", 20.0),
        child("smart/pb", "Child B", 180.0)
    ]);
    model["sheets"][0]["shapes"]
        .as_array_mut()
        .unwrap()
        .push(author);
    model
}
#[test]
fn native_zip_has_a_real_editable_drawing_and_linked_author() {
    let bytes = encode(&model());
    let drawing = text(&bytes, "xl/drawings/drawing1.xml");
    assert!(drawing.contains("<xdr:sp>"));
    assert!(drawing.contains("roundRect"));
    assert!(drawing.contains("中文 &amp; 😀"));
    assert!(text(&bytes, "xl/worksheets/sheet1.xml").contains("rIdDrawing"));
    assert!(
        text(&bytes, "xl/_rels/workbook.xml.rels")
            .contains(contract::SOURCE_PART.rsplit('/').next().unwrap())
    );
    let parsed = payload(&bytes);
    assert_eq!(parsed["sheets"][0]["shapes"][0]["id"], "shape-a");
    assert_eq!(
        parsed["sheets"][0]["shapes"][0]["sheetId"],
        "office-sheet-1"
    );
    assert_eq!(
        parsed["sheets"][0]["shapes"][0]["shapeData"],
        model()["sheets"][0]["shapes"][0]["shapeData"]
    );
}
#[test]
fn native_shape_without_author_sidecar_remains_an_editable_shape() {
    let bytes = remove_source(&encode(&model()));
    let parsed = payload(&bytes);
    let shape = &parsed["sheets"][0]["shapes"][0];
    assert_eq!(shape["source"]["preset"], "roundRect");
    assert_eq!(shape["geometry"]["width"], 120.0);
    assert_eq!(shape["shapeData"]["text"]["text"], "中文 & 😀");
    assert!(shape["metadata"]["officeShapeSource"]["anchorXml"].is_string());
}
#[test]
fn external_text_edits_override_old_author_and_retain_it_as_history_source() {
    let bytes = edit_text(&encode(&model()), "xl/drawings/drawing1.xml", |text| {
        text.replace("中文 &amp; 😀", "Edited externally")
    });
    let parsed = payload(&bytes);
    let shape = &parsed["sheets"][0]["shapes"][0];
    assert_eq!(shape["shapeData"]["text"]["text"], "Edited externally");
    assert_eq!(
        shape["metadata"]["retainedShapeAuthors"][0]["shapeData"]["text"]["text"],
        "中文 & 😀"
    );
}
#[test]
fn native_shape_deletion_does_not_restore_a_stale_author() {
    let bytes = edit_text(&encode(&model()), "xl/drawings/drawing1.xml", |text| {
        let mut root = office_io_common::conditional_format_xml::parse(&text).unwrap();
        root.replace_children(|_| true, Vec::new());
        root.render()
    });
    let parsed = payload(&bytes);
    assert!(parsed["sheets"][0].get("shapes").is_none());
}
#[test]
fn relocated_drawing_is_resolved_by_relationship_not_hardcoded_path() {
    let bytes = rewrite(&encode(&model()), |mut name, bytes| {
        let content = if name == "xl/worksheets/_rels/sheet1.xml.rels" {
            String::from_utf8(bytes)
                .unwrap()
                .replace("../drawings/drawing1.xml", "../customDrawings/moved.xml")
                .into_bytes()
        } else {
            bytes
        };
        if name == "xl/drawings/drawing1.xml" {
            name = "xl/customDrawings/moved.xml".into();
        }
        Some((name, content))
    });
    let parsed = payload(&bytes);
    assert_eq!(parsed["sheets"][0]["shapes"][0]["id"], "shape-a");
}
#[test]
fn shape_paint_picture_has_actual_image_part_and_external_change_invalidates_author() {
    let mut model = model();
    let png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==";
    model["sheets"][0]["shapes"][0]["shapeData"]["fill"] = json!({"kind":"picture","picture":{"mode":"stretch","resource":{"id":"image","name":"pixel","mimeType":"image/png","source":format!("data:image/png;base64,{png}"),"width":1,"height":1,"byteLength":70}}});
    let bytes = encode(&model);
    assert!(text(&bytes, "xl/drawings/_rels/drawing1.xml.rels").contains("/image"));
    let parsed = payload(&bytes);
    assert_eq!(
        parsed["sheets"][0]["shapes"][0]["shapeData"]["fill"],
        model["sheets"][0]["shapes"][0]["shapeData"]["fill"]
    );
    let changed = rewrite(&bytes, |name, mut bytes| {
        if name.starts_with("xl/media/shape") {
            bytes.push(0);
        }
        Some((name, bytes))
    });
    let shape = &payload(&changed)["sheets"][0]["shapes"][0];
    assert!(shape["metadata"]["retainedShapeAuthors"].is_array());
}
#[test]
fn missing_shape_media_fails_instead_of_exporting_a_dead_relationship() {
    let mut model = model();
    let png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==";
    model["sheets"][0]["shapes"][0]["shapeData"]["fill"] = json!({"kind":"picture","picture":{"mode":"stretch","resource":{"id":"image","name":"pixel","mimeType":"image/png","source":format!("data:image/png;base64,{png}"),"width":1,"height":1,"byteLength":70}}});
    let bytes = rewrite(&encode(&model), |name, bytes| {
        (!name.starts_with("xl/media/shape")).then_some((name, bytes))
    });
    assert!(crate::parser::parse_office_bytes(&bytes, "missing.xlsx").is_err());
}
#[test]
fn author_input_remains_unchanged_after_native_export() {
    let model = model();
    let before = model.clone();
    let _ = encode(&model);
    assert_eq!(model, before);
}
#[test]
fn native_group_with_unmapped_group_effect_keeps_actual_xml_and_resources() {
    let bytes = edit_text(
        &remove_source(&encode(&model())),
        "xl/drawings/drawing1.xml",
        |text| {
            text
        .replace("<xdr:sp>", r#"<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="9" name="Office group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="3000000"/><a:chOff x="0" y="0"/><a:chExt cx="4000000" cy="3000000"/></a:xfrm><a:effectLst/></xdr:grpSpPr><xdr:sp>"#)
        .replace("</xdr:sp>", "</xdr:sp></xdr:grpSp>")
        },
    );
    let parsed = payload(&bytes);
    assert_eq!(parsed["sheets"][0]["shapes"].as_array().unwrap().len(), 1);
    assert_eq!(
        parsed["sheets"][0]["drawingState"]["groups"]
            .as_array()
            .unwrap()
            .len(),
        1
    );
    assert!(parsed["sheets"][0].get("nativeDrawingAnchors").is_none());
    let mut value = model();
    let mut shapes = parsed["sheets"][0]["shapes"].clone();
    for shape in shapes.as_array_mut().unwrap() {
        shape["sheetId"] = json!("s");
    }
    value["sheets"][0]["shapes"] = shapes;
    value["sheets"][0]["drawingState"] = parsed["sheets"][0]["drawingState"].clone();
    let output = encode(&value);
    let drawing = text(&output, "xl/drawings/drawing1.xml");
    assert!(drawing.contains("<xdr:grpSp>"));
    assert!(drawing.contains("<a:effectLst"));
    assert_eq!(
        payload(&output)["sheets"][0]["shapes"]
            .as_array()
            .unwrap()
            .len(),
        1
    );
}
#[test]
fn external_theme_change_invalidates_the_matching_native_shape_author() {
    let parsed = payload(&remove_source(&encode(&model())));
    let mut shape = parsed["sheets"][0]["shapes"][0].clone();
    shape["sheetId"] = json!("s");
    shape["metadata"]["officeShapeSource"]["themeXml"] = json!(
        "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:themeElements><a:clrScheme name=\"Office\"><a:accent1><a:srgbClr val=\"FF0000\"/></a:accent1></a:clrScheme></a:themeElements></a:theme>"
    );
    let mut model = model();
    model["sheets"][0]["shapes"] = json!([shape]);
    let bytes = encode(&model);
    assert!(text(&bytes, "xl/theme/theme1.xml").contains("FF0000"));
    let changed = edit_text(&bytes, "xl/theme/theme1.xml", |text| {
        text.replace("FF0000", "0000FF")
    });
    let parsed = payload(&changed);
    assert!(parsed["sheets"][0]["shapes"][0]["metadata"]["retainedShapeAuthors"].is_array());
}
#[test]
fn nested_authored_shape_groups_are_real_native_containers_and_restore_the_proven_graph() {
    let model = grouped_model();
    let bytes = encode(&model);
    let root =
        office_io_common::conditional_format_xml::parse(&text(&bytes, "xl/drawings/drawing1.xml"))
            .unwrap();
    assert_eq!(root.descendants("grpSp").len(), 2);
    assert_eq!(root.descendants("sp").len(), 2);
    let parsed = payload(&bytes);
    assert_eq!(
        parsed["sheets"][0]["drawingState"],
        model["sheets"][0]["drawingState"]
    );
    assert_eq!(parsed["sheets"][0]["shapes"].as_array().unwrap().len(), 2);
    assert!(parsed["sheets"][0].get("nativeDrawingAnchors").is_none());
}
#[test]
fn changed_native_group_is_editable_current_geometry_with_old_authors_only_as_provenance() {
    let changed = edit_text(
        &encode(&grouped_model()),
        "xl/drawings/drawing1.xml",
        |text| text.replace("中文 &amp; 😀", "Current group text"),
    );
    let parsed = payload(&changed);
    let shapes = parsed["sheets"][0]["shapes"].as_array().unwrap();
    assert_eq!(shapes.len(), 2);
    assert!(
        shapes
            .iter()
            .all(|shape| shape["shapeData"]["text"]["text"] == "Current group text")
    );
    assert_eq!(
        shapes[0]["metadata"]["retainedShapeAuthors"][0]["shapeData"]["text"]["text"],
        "中文 & 😀"
    );
    assert_ne!(
        parsed["sheets"][0]["drawingState"],
        grouped_model()["sheets"][0]["drawingState"]
    );
    let mut model = model();
    model["sheets"][0]["shapes"] = json!(
        shapes
            .iter()
            .map(|shape| {
                let mut shape = shape.clone();
                shape["sheetId"] = json!("s");
                shape
            })
            .collect::<Vec<_>>()
    );
    model["sheets"][0]["drawingState"] = parsed["sheets"][0]["drawingState"].clone();
    let reopened = payload(&encode(&model));
    assert_eq!(
        reopened["sheets"][0]["shapes"][0]["shapeData"]["text"]["text"],
        "Current group text"
    );
    assert!(reopened["sheets"][0].get("nativeDrawingAnchors").is_none());
}
fn diagram_cache_part(bytes: &[u8]) -> String {
    let archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    archive
        .file_names()
        .map(|name| name.unwrap().into_owned())
        .find(|name| name.starts_with("xl/diagrams/drawing") && name.ends_with(".xml"))
        .unwrap()
}
#[test]
fn smart_art_cache_contains_real_presentation_objects_and_restores_only_its_proven_logical_owner() {
    let value = smart_art_model();
    let bytes = encode(&value);
    let drawing =
        office_io_common::conditional_format_xml::parse(&text(&bytes, "xl/drawings/drawing1.xml"))
            .unwrap();
    assert_eq!(drawing.descendants("graphicFrame").len(), 1);
    assert_eq!(drawing.descendants("sp").len(), 1);
    let cache = text(&bytes, &diagram_cache_part(&bytes));
    assert!(cache.contains("Child A"));
    assert!(cache.contains("Child B"));
    let parsed = payload(&bytes);
    assert_eq!(parsed["sheets"][0]["shapes"].as_array().unwrap().len(), 2);
    assert_eq!(
        parsed["sheets"][0]["shapes"][1]["shapeData"]["smartArt"],
        value["sheets"][0]["shapes"][1]["shapeData"]["smartArt"]
    );
    assert!(parsed["sheets"][0].get("nativeDrawingAnchors").is_none());
}
#[test]
fn external_smart_art_cache_edits_keep_current_editable_diagram_and_prior_author_provenance() {
    let bytes = encode(&smart_art_model());
    let cache = diagram_cache_part(&bytes);
    let changed = edit_text(&bytes, &cache, |text| {
        text.replace("Child A", "Externally modified")
    });
    let parsed = payload(&changed);
    let shapes = parsed["sheets"][0]["shapes"].as_array().unwrap();
    assert_eq!(shapes.len(), 2);
    let owner = shapes
        .iter()
        .find(|shape| shape["shapeData"]["smartArt"].is_object())
        .unwrap();
    let presentation = owner["shapeData"]["smartArt"]["presentationShapes"]
        .as_object()
        .unwrap();
    assert!(
        presentation
            .values()
            .any(|shape| shape["data"]["text"]["text"] == "Externally modified")
    );
    assert_eq!(owner["metadata"]["retainedShapeAuthors"][0]["id"], "smart");
    assert!(parsed["sheets"][0].get("nativeDrawingAnchors").is_none());
}
#[test]
fn chart_and_shape_share_unique_drawing_identity_space() {
    let mut model = model();
    model["sheets"][0]["cells"] = json!({"0:0":{"value":"Category"},"0:1":{"value":"Value"},"1:0":{"value":"A"},"1:1":{"value":12},"2:0":{"value":"B"},"2:1":{"value":24}});
    model["charts"] = json!([{"id":"chart","sheetId":"s","type":"line","categoryField":0,"valueFields":[1],"source":{"orientation":"columns","range":{"startRow":0,"startCol":0,"endRow":2,"endCol":1}},"position":{"x":10,"y":20},"size":{"width":480,"height":300},"options":{}}]);
    let bytes = encode(&model);
    let drawing = text(&bytes, "xl/drawings/drawing1.xml");
    let root = office_io_common::conditional_format_xml::parse(&drawing).unwrap();
    let ids = root
        .descendants("cNvPr")
        .iter()
        .map(|node| node.attribute_ns("", "id").unwrap().to_owned())
        .collect::<std::collections::BTreeSet<_>>();
    assert_eq!(ids.len(), 2);
    assert!(drawing.contains("<xdr:graphicFrame"));
    assert!(drawing.contains("<xdr:sp>"));
    let parsed = payload(&bytes);
    assert_eq!(parsed["sheets"][0]["shapes"][0]["id"], "shape-a");
}
