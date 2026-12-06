//! Native VML source, editable projection and native DrawingML re-open contracts.

use std::io::{Cursor, Read, Write};

use serde_json::{Value, json};
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

use crate::parse_office_bytes;

const VML: &str = r##"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">
    <v:shapetype id="guide" coordorigin="10,10" coordsize="100,100" adj="40" path="m10,10c40,10,80,20,@0,80qx10,60xe">
      <v:formulas><v:f eqn="sum #0 30 0"/></v:formulas>
    </v:shapetype>
    <v:shape id="Curve" type="#guide" style="position:absolute;margin-left:20px;margin-top:30px;width:100px;height:80px" adj="50" fillcolor="#aa5500">
      <v:stroke dashstyle="dash" opacity="0.5"/><x:ClientData ObjectType="Shape"><x:Anchor>1, 12, 2, 7, 3, 5, 6, 4</x:Anchor><x:MoveWithCells/></x:ClientData>
    </v:shape>
    <v:group id="Group" style="position:absolute;left:200px;top:40px;width:200px;height:100px" coordorigin="10,20" coordsize="1000,1000">
      <v:rect id="First" style="left:110;top:120;width:100;height:200"/>
      <v:group id="Inner" style="left:210;top:220;width:200;height:200" coordsize="100,100">
        <v:oval id="Second" style="left:5;top:10;width:50;height:25"/>
      </v:group>
    </v:group>
</xml>"##;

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
    writer.finish().expect("finish output ZIP").into_inner()
}

fn office_model(bytes: &[u8], name: &str) -> Value {
    let value =
        serde_json::to_value(parse_office_bytes(bytes, name).expect("parse native Office drawing"))
            .expect("serialize Office drawing payload");
    value["payload"]["data"].clone()
}

#[test]
fn workbook_projects_templated_curve_and_nested_group_with_no_native_author_sidecar() {
    let mut workbook = json!({"kind":"workbook","id":"vml","name":"VML","sheets":[{"id":"s","name":"Sheet1","cells":{},"shapes":[{
        "id":"placeholder","sheetId":"s","geometry":{"width":80,"height":40,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":20,"f":30}},
        "source":{"kind":"preset","preset":"rect"}}]}]});
    let base = office_writer::export_xlsx_bytes(&workbook.to_string())
        .expect("write base workbook")
        .0;
    let mut legacy = rewrite(&base, |name, data| {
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

    workbook["sheets"][0]["shapes"] = sheet["shapes"].clone();
    for shape in workbook["sheets"][0]["shapes"]
        .as_array_mut()
        .expect("workbook author shapes")
    {
        shape["sheetId"] = json!("s");
    }
    workbook["sheets"][0]["drawingState"] = sheet["drawingState"].clone();
    workbook["sheets"][0]["shapes"][0]["shapeData"]["stroke"]["fill"]["color"] = json!("#551100");
    let saved = office_writer::export_xlsx_bytes(&workbook.to_string())
        .expect("write native drawing")
        .0;
    let drawing = part(&saved, "xl/drawings/drawing1.xml");
    assert!(
        drawing.contains("cubicBezTo")
            && drawing.contains("xdr:grpSp")
            && drawing.contains("551100"),
        "curve edit and groups persist as DrawingML"
    );
    let saved = rewrite(&saved, |name, data| {
        (name != office_io_common::sheet_shape::SOURCE_PART).then_some((name.into(), data))
    });
    let saved = remove_relationship(&saved, "xl/_rels/workbook.xml.rels", "rIdOfficeSheetShapes");
    assert_eq!(
        office_model(&saved, "native.xlsx")["sheets"][0]["drawingState"]["groups"]
            .as_array()
            .map(Vec::len),
        Some(2),
        "ordinary OOXML readers see the group hierarchy"
    );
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
