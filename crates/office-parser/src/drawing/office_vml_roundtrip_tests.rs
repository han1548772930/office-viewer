//! Native VML source, editable projection and native DrawingML re-open contracts.

use std::io::{Cursor, Read, Write};

use serde_json::{Value, json};
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

use crate::parse_office_bytes;

const VML: &str = r##"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
    <v:shapetype id="guide" coordorigin="10,10" coordsize="100,100" adj="40" path="m10,10c40,10,80,20,@0,80qx10,60xe">
      <v:formulas><v:f eqn="sum #0 30 0"/></v:formulas>
    </v:shapetype>
    <v:shape id="Curve" type="#guide" style="position:absolute;margin-left:20px;margin-top:30px;width:100px;height:80px" adj="50" fillcolor="#aa5500">
      <v:stroke dashstyle="dash" opacity="0.5"/><x:ClientData ObjectType="Shape"><x:Anchor>1, 12, 2, 7, 3, 5, 6, 4</x:Anchor><x:MoveWithCells/></x:ClientData>
    </v:shape>
    <v:group id="Group" style="position:absolute;left:200px;top:40px;width:200px;height:100px" coordorigin="10,20" coordsize="1000,1000">
      <v:rect id="First" style="left:110;top:120;width:100;height:200">
        <v:shadow on="t" color="#224466" opacity="32768f" offset="0px,6px" matrix="65535f,13107f,-13107f,26214f,0,0"/>
      </v:rect>
      <v:shape id="Photo" type="#_x0000_t75" style="left:310;top:420;width:300;height:400">
        <v:imagedata r:id="legacyImage" cropleft="16384f" croptop="10%"/>
      </v:shape>
      <v:group id="Inner" style="left:210;top:220;width:200;height:200" coordsize="100,100">
        <v:oval id="Second" style="left:5;top:10;width:50;height:25"/>
      </v:group>
    </v:group>
    <v:shape id="WordArt" type="#_x0000_t156" style="position:absolute;left:12px;top:15px;width:200px;height:48px" fillcolor="#ff4400">
      <v:fill opacity="0.5"/><v:stroke color="#0044aa" weight="2px"/>
      <v:textpath on="t" fitshape="t" style="font-family:Arial;font-size:26px" string="Wave Art"/>
    </v:shape>
</xml>"##;
const PNG: &str = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==";
const IMAGE_RELS: &str = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="legacyImage" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/legacy.png"/></Relationships>"#;

fn part(bytes: &[u8], name: &str) -> String {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).expect("open office ZIP");
    let mut xml = String::new();
    archive
        .by_name(name)
        .expect("find XML part")
        .read_to_string(&mut xml)
        .expect("read XML part");
    xml
}

fn rewrite(bytes: &[u8], edit: impl Fn(&str, Vec<u8>) -> Option<(String, Vec<u8>)>) -> Vec<u8> {
    rewrite_with_parts(bytes, &[], edit)
}

fn rewrite_with_parts(
    bytes: &[u8],
    added: &[(&str, &[u8])],
    edit: impl Fn(&str, Vec<u8>) -> Option<(String, Vec<u8>)>,
) -> Vec<u8> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).expect("open source office ZIP");
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let mut part = archive
            .by_index(index)
            .expect("read source part descriptor");
        let name = part.name().expect("UTF-8 part name").into_owned();
        let mut input = Vec::new();
        part.read_to_end(&mut input).expect("read source part");
        if let Some((name, bytes)) = edit(&name, input) {
            writer
                .start_file(name, SimpleFileOptions::default())
                .expect("open output part");
            writer.write_all(&bytes).expect("write output part");
        }
    }
    for &(name, bytes) in added {
        writer
            .start_file(name, SimpleFileOptions::default())
            .expect("open extra part");
        writer.write_all(bytes).expect("write extra part");
    }
    writer.finish().expect("finish output ZIP").into_inner()
}

fn with_png_type(xml: String) -> String {
    if xml.contains("Extension=\"png\"") {
        xml
    } else {
        xml.replace(
            "</Types>",
            "<Default Extension=\"png\" ContentType=\"image/png\"/></Types>",
        )
    }
}

fn office_model(bytes: &[u8], name: &str) -> Value {
    let value =
        serde_json::to_value(parse_office_bytes(bytes, name).expect("parse native Office drawing"))
            .expect("serialize Office drawing payload");
    value["payload"]["data"].clone()
}

#[test]
fn workbook_projects_templated_curve_and_nested_picture_group_without_author_sidecar() {
    let mut workbook = json!({"kind":"workbook","id":"vml","name":"VML","sheets":[{"id":"s","name":"Sheet1","cells":{},"shapes":[{
        "id":"placeholder","sheetId":"s","geometry":{"width":80,"height":40,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":20,"f":30}},
        "source":{"kind":"preset","preset":"rect"}}]}]});
    let base = office_writer::export_xlsx_bytes(&workbook.to_string())
        .expect("write base workbook")
        .0;
    let png =
        office_io_common::document_custom_xml::decode_resource(PNG).expect("decode PNG fixture");
    let additions = [
        ("xl/drawings/_rels/legacy.vml.rels", IMAGE_RELS.as_bytes()),
        ("xl/media/legacy.png", png.as_slice()),
    ];
    let mut legacy = rewrite_with_parts(&base, &additions, |name, data| {
        if name == office_io_common::sheet_shape::SOURCE_PART {
            return None;
        }
        if name == "xl/drawings/drawing1.xml" {
            return Some(("xl/drawings/legacy.vml".into(), VML.as_bytes().to_vec()));
        }
        let edit: &[(&str, &str)] = match name {
            "xl/worksheets/_rels/sheet1.xml.rels" => &[
                ("/drawing\"", "/vmlDrawing\""),
                ("../drawings/drawing1.xml", "../drawings/legacy.vml"),
            ],
            "xl/worksheets/sheet1.xml" => &[
                ("<drawing ", "<legacyDrawing "),
                ("</drawing>", "</legacyDrawing>"),
            ],
            "[Content_Types].xml" => &[
                ("/xl/drawings/drawing1.xml", "/xl/drawings/legacy.vml"),
                (
                    "application/vnd.openxmlformats-officedocument.drawing+xml",
                    "application/vnd.openxmlformats-officedocument.vmlDrawing",
                ),
            ],
            _ => return Some((name.into(), data)),
        };
        let mut xml = String::from_utf8(data).expect("part is UTF-8 XML");
        for (from, to) in edit {
            xml = xml.replace(from, to);
        }
        if name == "[Content_Types].xml" {
            xml = with_png_type(xml);
        }
        Some((name.into(), xml.into_bytes()))
    });
    legacy = remove_relationship(
        &legacy,
        "xl/_rels/workbook.xml.rels",
        "rIdOfficeSheetShapes",
    );
    let payload = office_model(&legacy, "legacy.xlsx");
    let sheet = &payload["sheets"][0];
    assert_eq!(
        sheet["shapes"][0]["source"]["geometry"]["paths"][0]["commands"][1]["kind"], "cubic",
        "legacy curve becomes editable controls"
    );
    assert_eq!(
        sheet["shapes"][0]["placement"]["from"]["columnOffset"], 12.0,
        "VML cell offsets stay in pixels"
    );
    assert_eq!(
        sheet["shapes"][1]["geometry"]["matrix"]["e"], 220.0,
        "group coordinates map through the frame origin and scale"
    );
    assert_eq!(
        sheet["drawingState"]["groups"].as_array().map(Vec::len),
        Some(2),
        "nested group hierarchy survives import"
    );
    let group = &sheet["drawingState"]["groups"][1];
    assert_eq!(
        group["members"][1]["kind"], "image",
        "source order is retained"
    );
    assert_eq!(group["members"][1]["id"], sheet["images"][0]["id"]);
    assert_eq!(sheet["images"][0]["drawingGeometry"]["matrix"]["e"], 260.0);
    assert_eq!(
        sheet["images"][0]["resource"]["source"],
        format!("data:image/png;base64,{PNG}")
    );
    let shadow = &sheet["shapes"][1]["shapeData"]["effects"]["shadow"];
    assert_eq!(shadow["opacity"], 0.5);
    assert_eq!(shadow["angle"], 90.0);
    assert_eq!(shadow["scaleY"], 0.4);
    assert_eq!(shadow["skewX"], -20000.0 / 60000.0);
    assert_eq!(shadow["skewY"], 20000.0 / 60000.0);
    let art = &sheet["shapes"][3]["shapeData"]["text"];
    assert_eq!(art["warp"]["preset"], "textWave1");
    assert_eq!(art["fill"]["opacity"], 0.5);
    assert_eq!(art["stroke"]["width"], 2.0);

    workbook["sheets"][0]["shapes"] = sheet["shapes"].clone();
    for shape in workbook["sheets"][0]["shapes"]
        .as_array_mut()
        .expect("workbook author shapes")
    {
        shape["sheetId"] = json!("s");
    }
    workbook["sheets"][0]["drawingState"] = sheet["drawingState"].clone();
    workbook["sheets"][0]["images"] = sheet["images"].clone();
    workbook["sheets"][0]["shapes"][0]["shapeData"]["stroke"]["fill"]["color"] = json!("#551100");
    let art = &mut workbook["sheets"][0]["shapes"][3]["shapeData"]["text"];
    art["warp"]["adjustments"] = json!({"adj1":14_500});
    art["fontScale"] = json!(82_000);
    let saved = office_writer::export_xlsx_bytes(&workbook.to_string())
        .expect("write native drawing")
        .0;
    let drawing = part(&saved, "xl/drawings/drawing1.xml");
    assert!(
        drawing.contains("cubicBezTo")
            && drawing.contains("xdr:grpSp")
            && drawing.contains("xdr:pic")
            && drawing.contains("l=\"25000\"")
            && drawing.contains("t=\"10000\"")
            && drawing.contains("a:outerShdw")
            && drawing.contains("sy=\"40000\"")
            && drawing.contains("kx=\"-20000\"")
            && drawing.contains("ky=\"20000\"")
            && drawing.contains("224466")
            && drawing.contains("551100")
            && drawing.contains("prst=\"textWave1\"")
            && drawing.contains("fmla=\"val 14500\""),
        "curve edit and groups persist as DrawingML"
    );
    let saved = rewrite(&saved, |name, data| {
        (name != office_io_common::sheet_shape::SOURCE_PART).then_some((name.into(), data))
    });
    let saved = remove_relationship(&saved, "xl/_rels/workbook.xml.rels", "rIdOfficeSheetShapes");
    let result = office_model(&saved, "native.xlsx");
    assert_eq!(
        result["sheets"][0]["images"][0]["resource"]["source"],
        format!("data:image/png;base64,{PNG}")
    );
    assert_eq!(
        result["sheets"][0]["drawingState"]["groups"]
            .as_array()
            .map(Vec::len),
        Some(2),
        "ordinary OOXML readers see the group hierarchy"
    );
    let shapes = result["sheets"][0]["shapes"]
        .as_array()
        .expect("native shapes");
    let native_shadow = &shapes
        .iter()
        .find(|shape| shape["name"] == "First")
        .expect("native shadowed shape")["shapeData"]["effects"]["shadow"];
    for key in ["scaleX", "scaleY", "skewX", "skewY"] {
        assert_eq!(native_shadow[key], shadow[key]);
    }
    let art = &shapes
        .iter()
        .find(|shape| shape["name"] == "WordArt")
        .expect("native WordArt")["shapeData"]["text"];
    assert_eq!(art["warp"]["adjustments"]["adj1"], 14_500);
    assert_eq!(art["fontScale"], 82_000.0);
    assert_eq!(art["runs"][0]["stroke"]["fill"]["color"], "#0044AA");
}

#[test]
fn word_wordart_reopens_native_gradient_outline_and_adjustment() {
    let document = json!({"kind":"document","id":"wordart","name":"WordArt",
    "page":{"width":816,"height":1056,"marginTop":72,"marginBottom":72,"marginLeft":72,"marginRight":72},
    "blocks":[{"id":"p","type":"paragraph","runs":[
        {"id":"art-run","text":"\u{fffc}","metadata":{"shapeAtom":{"version":1,"shapeId":"art","runId":"art-run"}}}
    ]}],
    "shapes":[{"id":"art","name":"WordArt","geometry":{"width":210,"height":60,
        "matrix":{"a":1,"b":0,"c":0,"d":1,"e":0,"f":0}},
        "source":{"kind":"preset","preset":"rect"},
        "placement":{"anchor":{"paragraphId":"p","runId":"art-run"},"wrappingStyle":"inline"},
        "shapeData":{"version":1,"fill":{"kind":"none"},"isTextBox":true,
            "text":{"text":"Native art","autoFit":"shrink","fontScale":89_000,"fontSize":31,
                "warp":{"preset":"textWave1","adjustments":{"adj1":15_000}},
                "stroke":{"width":2,"fill":{"kind":"solid","color":"#213141","opacity":0.45}},
                "fill":{"kind":"gradient","gradient":{"kind":"linear","angle":45,"scaled":true,"stops":[
                    {"position":0,"color":"#2255AA","opacity":0.25},{"position":1,"color":"#AA5522","opacity":0.8}
                ]}}
            }
        }
    }]});
    let bytes = office_writer::export_docx_bytes(&document.to_string())
        .expect("write WordArt")
        .0;
    let native = part(&bytes, "word/document.xml");
    assert!(native.contains("fromWordArt=\"1\"") && native.contains("prst=\"textWave1\""));
    assert!(native.contains("w14:textFill") && native.contains("w14:gradFill"));
    assert!(native.contains("w14:textOutline") && native.contains("w14:val=\"45000\""));
    let bytes = rewrite(&bytes, |name, data| {
        (name != office_io_common::document_shape::SOURCE_PART).then_some((name.into(), data))
    });
    let bytes = remove_relationship(&bytes, "word/_rels/document.xml.rels", "rIdDocumentShapes");
    let reopened = office_model(&bytes, "art.docx");
    let art = &reopened["documentShapes"][0]["shapeData"]["text"];
    assert_eq!(art["text"], "Native art");
    assert_eq!(art["warp"]["adjustments"]["adj1"], 15_000);
    assert_eq!(art["fontScale"], 89_000.0);
    let run = &art["runs"][0];
    assert_eq!(run["fill"]["gradient"]["stops"][0]["opacity"], 0.25);
    assert_eq!(run["fill"]["gradient"]["scaled"], true);
    assert_eq!(run["stroke"]["fill"]["opacity"], 0.45);
}

fn remove_relationship(bytes: &[u8], path: &str, relationship: &str) -> Vec<u8> {
    use office_io_common::conditional_format_xml;

    rewrite(bytes, |name, data| {
        if name != path {
            return Some((name.into(), data));
        }
        let mut xml = conditional_format_xml::parse(
            &String::from_utf8(data).expect("UTF-8 relationship part"),
        )
        .expect("parse relationship part");
        xml.replace_children(
            |element| element.attribute_ns("", "Id") == Some(relationship),
            Vec::new(),
        );
        Some((name.into(), xml.render().into_bytes()))
    })
}

#[test]
fn word_vml_group_keeps_curves_text_and_pictures_at_the_actual_story_anchor() {
    use office_io_common::conditional_format_xml::{self as xml, Element};
    use office_io_common::document_shape::WORD_NS;

    fn replace_drawing(node: &mut Element, pict: &Element) -> bool {
        if node.is(WORD_NS, "drawing") {
            *node = pict.clone();
            return true;
        }
        node.children
            .iter_mut()
            .any(|child| replace_drawing(child, pict))
    }

    let mut document = json!({"kind":"document","id":"vml","name":"VML", "page":{
        "width":816,"height":1056,"marginTop":72,"marginBottom":72,"marginLeft":72,"marginRight":72},
        "blocks":[{"id":"paragraph","type":"paragraph","runs":[{"id":"before","text":"Before "},
            {"id":"shape-run","text":"\u{fffc}","metadata":{"shapeAtom":{"version":1,"shapeId":"placeholder","runId":"shape-run"}}},
            {"id":"after","text":" After"}]}],
        "shapes":[{"id":"placeholder","geometry":{"width":80,"height":40,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":0,"f":0}},
        "source":{"kind":"preset","preset":"rect"},"placement":{"anchor":{"paragraphId":"paragraph","runId":"shape-run"},"wrappingStyle":"inline"}}]});
    let bytes = office_writer::export_docx_bytes(&document.to_string())
        .expect("write base document")
        .0;
    let legacy = r##"<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
      xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w10="urn:schemas-microsoft-com:office:word" xmlns:o="urn:schemas-microsoft-com:office:office">
      <v:shapetype id="curve" coordsize="100,100" path="m0,0c20,10,80,30,100,100xe"/>
      <v:group id="Word group" coordsize="100,100" style="position:absolute;margin-left:30pt;margin-top:15pt;width:150pt;height:75pt;mso-position-horizontal-relative:page">
        <w10:wrap type="square" side="left"/>
        <v:shape id="Curve" type="#curve" style="left:5;top:5;width:45;height:80"/>
        <v:rect id="Photo" style="left:57;top:40;width:25;height:30">
          <v:imagedata o:relid="legacyImage" o:title="Group photo" cropleft="8192f"/>
        </v:rect>
        <v:rect id="Label" style="left:55;top:10;width:35;height:25" fillcolor="#eeeeee">
          <v:shadow on="t" matrix="26214f,-13107f,13107f,65535f" offset="6px,0px"/>
          <v:textbox inset="2pt,3pt,2pt,3pt"><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="24"/></w:rPr><w:t>Label</w:t></w:r></w:p></w:txbxContent></v:textbox>
        </v:rect>
      </v:group></w:pict>"##;
    let pict = xml::parse(legacy).expect("VML picture XML");
    let png =
        office_io_common::document_custom_xml::decode_resource(PNG).expect("decode PNG fixture");
    let bytes = rewrite_with_parts(&bytes, &[("word/media/legacy.png", &png)], |name, data| {
        if name == office_io_common::document_shape::SOURCE_PART {
            return None;
        }
        if name == "[Content_Types].xml" {
            return Some((
                name.into(),
                with_png_type(String::from_utf8(data).expect("OPC content types")).into_bytes(),
            ));
        }
        if name == "word/_rels/document.xml.rels" {
            let mut relationships =
                xml::parse(&String::from_utf8(data).expect("Word related parts"))
                    .expect("read relationships");
            let image = xml::parse(&IMAGE_RELS.replace("../media/", "media/"))
                .expect("picture relationship");
            for relationship in image.children {
                relationships.push(relationship);
            }
            return Some((name.into(), relationships.render().into_bytes()));
        }
        if name != "word/document.xml" {
            return Some((name.into(), data));
        }
        let mut document = xml::parse(&String::from_utf8(data).expect("document is XML"))
            .expect("read base document");
        assert!(
            replace_drawing(&mut document, &pict),
            "source has a real native drawing run"
        );
        Some((name.into(), document.render().into_bytes()))
    });
    let bytes = remove_relationship(&bytes, "word/_rels/document.xml.rels", "rIdDocumentShapes");
    let data = office_model(&bytes, "legacy.docx");
    let shapes = data["documentShapes"]
        .as_array()
        .expect("editable Word drawing members");
    assert_eq!(shapes.len(), 2, "each native member is editable");
    let shadow = &shapes[1]["shapeData"]["effects"]["shadow"];
    assert_eq!(shadow["scaleX"], 0.4);
    assert_eq!(shadow["skewX"], 20000.0 / 60000.0);
    assert_eq!(shadow["skewY"], -20000.0 / 60000.0);
    assert_eq!(
        shapes[0]["placement"]["positionH"]["posOffset"], 40.0,
        "the page-relative position is separate from local geometry"
    );
    assert_eq!(
        shapes[0]["placement"]["wrapSide"], "left",
        "floating wrap follows the VML host"
    );
    assert_eq!(
        shapes[1]["shapeData"]["text"]["runs"][0]["bold"], true,
        "VML label typography remains editable"
    );
    assert_eq!(
        shapes[1]["shapeData"]["text"]["align"], "center",
        "the textbox paragraph alignment is restored"
    );
    assert_eq!(
        data["documentDrawingState"]["rootOrder"][0]["kind"], "group",
        "the Office group owns its shape and picture members"
    );
    let imported =
        crate::document_shapes::prepare(&bytes).expect("read picture from the Word story");
    let run_ids: std::collections::BTreeSet<_> = imported
        .markers
        .values()
        .filter_map(|item| item["placement"]["anchor"]["runId"].as_str())
        .collect();
    assert_eq!(
        run_ids.len(),
        3,
        "each group member has an independent reference run"
    );
    let image = imported
        .markers
        .values()
        .find(|item| item.get("image").is_some())
        .expect("editable picture atom");
    assert_eq!(
        image["image"]["src"],
        format!("data:image/png;base64,{PNG}")
    );
    assert_eq!(image["image"]["crop"]["left"], 0.125);

    document["shapes"] = data["documentShapes"].clone();
    document["drawingState"] = data["documentDrawingState"].clone();
    let runs = document["blocks"][0]["runs"]
        .as_array_mut()
        .expect("author runs");
    runs.splice(1..2, [
        json!({"id":"legacy-curve","text":"\u{fffc}","metadata":{"shapeAtom":{"version":1,"shapeId":shapes[0]["id"],"runId":"legacy-curve"}}}),
        json!({"id":"legacy-photo","text":"\u{fffc}","metadata":{"imageAtom":{"version":1,"imageId":image["id"],"runId":"legacy-photo","image":image["image"]}}}),
        json!({"id":"legacy-label","text":"\u{fffc}","metadata":{"shapeAtom":{"version":1,"shapeId":shapes[1]["id"],"runId":"legacy-label"}}}),
    ]);
    document["drawingState"]["groups"][0]["placement"]["anchor"] =
        json!({"paragraphId":"paragraph","runId":"legacy-curve"});
    for (index, name) in ["legacy-curve", "legacy-label"].into_iter().enumerate() {
        document["shapes"][index]["placement"]["anchor"] =
            json!({"paragraphId":"paragraph","runId":name});
    }
    document["shapes"][1]["shapeData"]["text"]["runs"][0]["text"] = json!("Edited label");
    document["shapes"][1]["shapeData"]["text"]["text"] = json!("Edited label");
    let saved = office_writer::export_docx_bytes(&document.to_string())
        .expect("write editable native group")
        .0;
    let contents = part(&saved, "word/document.xml");
    assert!(
        contents.contains("wpg:wgp")
            && contents.contains("cubicBezTo")
            && contents.contains("pic:pic")
            && contents.contains("a:outerShdw")
            && contents.contains("sx=\"40000\"")
            && contents.contains("kx=\"20000\"")
            && contents.contains("ky=\"-20000\"")
            && contents.contains("l=\"12500\"")
            && contents.contains("Edited label"),
        "Word receives native geometry, hierarchy and the edited label"
    );
    let saved = rewrite(&saved, |name, data| {
        (name != office_io_common::document_shape::SOURCE_PART).then_some((name.into(), data))
    });
    let saved = remove_relationship(&saved, "word/_rels/document.xml.rels", "rIdDocumentShapes");
    let native = office_model(&saved, "native.docx");
    assert_eq!(
        native["documentShapes"].as_array().map(Vec::len),
        Some(2),
        "the generated native Word group can reopen independently"
    );
    let native_shadow = &native["documentShapes"][1]["shapeData"]["effects"]["shadow"];
    for key in ["scaleX", "scaleY", "skewX", "skewY"] {
        assert_eq!(native_shadow[key], shadow[key]);
    }
    let reopened = crate::document_shapes::prepare(&saved).expect("read the generated mixed group");
    assert!(
        reopened
            .markers
            .values()
            .any(|item| item["image"]["src"] == format!("data:image/png;base64,{PNG}")),
        "the generated Word group has a live image relationship without the author part"
    );
}
