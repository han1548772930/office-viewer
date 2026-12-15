//! DOC-22. Native-only objects must survive the writer and parser without a file directory.

use std::io::{Cursor, Read};

use serde_json::{Value, json};
use zip::ZipArchive;

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PNG: &str =
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=";

fn model() -> Value {
    let object = format!(
        r#"<w:object xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        xmlns:r="{REL}" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:v="urn:schemas-microsoft-com:vml">
        <v:shape id="unrelated" style="width:8pt;height:6pt"/>
        <v:shape id="preview" style="width:40pt;height:30pt"><v:imagedata r:id="image"/></v:shape>
        <o:OLEObject Type="Embed" ProgID="Package" ShapeID="preview" r:id="file"/></w:object>"#
    );
    let source = json!({
        "version":1, "program":"Package", "objectXml":object, "nativePackageOnly":true,
        "package":{"version":1, "ownerPart":"word/document.xml", "relationships":[
            {"id":"file","kind":format!("{REL}/oleObject"),"target":"embeddings/item.bin","external":false},
            {"id":"image","kind":format!("{REL}/image"),"target":"media/icon.png","external":false}
        ], "parts":[
            {"partName":"word/embeddings/item.bin","contentType":"application/vnd.openxmlformats-officedocument.oleObject","dataBase64":"AQIDBA=="},
            {"partName":"word/media/icon.png","contentType":"image/png","dataBase64":PNG}
        ]}
    });
    json!({"kind":"document","id":"opaque","name":"Opaque","blocks":[
        {"id":"p","type":"paragraph","runs":[{"text":"Before"},
         {"id":"attachment","text":"\u{fffc}","metadata":{"officeNativeEmbeddedSource":source,
             "imageAtom":{"image":{"width":120.0,"height":100.0}}}},
         {"text":"After"}]}
    ]})
}

#[test]
fn native_package_keeps_its_binary_and_own_preview() {
    let (bytes, _) = office_writer::export_docx_bytes(&model().to_string())
        .expect("native-only source should export");
    let mut archive = ZipArchive::new(Cursor::new(&bytes)).expect("OPC archive");
    let mut body = String::new();
    archive
        .by_name("word/document.xml")
        .expect("main story")
        .read_to_string(&mut body)
        .expect("story text");
    assert!(
        body.contains("Before") && body.contains("After"),
        "both neighboring runs survive"
    );
    assert!(
        body.contains(r#"id="unrelated""#) && body.contains("width:8pt;height:6pt"),
        "unrelated shapes must keep their own identity and dimensions"
    );
    assert!(
        body.contains("width:90pt;height:75pt"),
        "only the OLE preview takes the edited dimensions"
    );
    let parsed = office_parser::parse_document_bytes(&bytes, "opaque.docx")
        .expect("reopen with both relationships");
    let dto = serde_json::to_string(&parsed.payload).expect("reopened document");
    let reopened = serde_json::to_value(&parsed.payload).expect("image model");
    fn contains_preview(value: &serde_json::Value) -> bool {
        match value {
            serde_json::Value::Object(map) => {
                map.get("width").and_then(serde_json::Value::as_f64) == Some(120.0)
                    && map.get("height").and_then(serde_json::Value::as_f64) == Some(100.0)
                    && map.contains_key("src")
                    || map.values().any(contains_preview)
            }
            serde_json::Value::Array(items) => items.iter().any(contains_preview),
            _ => false,
        }
    }
    assert!(
        contains_preview(&reopened),
        "ShapeID selects the edited preview, not the first VML sibling"
    );
    assert!(
        dto.contains("officeNativeEmbeddedSource") && dto.contains("AQIDBA==") && dto.contains(PNG),
        "the file and image must still resolve from the native object"
    );
}

#[test]
fn dangling_and_mistyped_relationships_cannot_bind_to_unrelated_story_ids() {
    for retained in [true, false] {
        for invalid in ["object-kind", "image-kind", "missing", "double-id"] {
            let mut model = model();
            let source =
                &mut model["blocks"][0]["runs"][1]["metadata"]["officeNativeEmbeddedSource"];
            source["nativePackageOnly"] = json!(retained);
            match invalid {
                "object-kind" => {
                    source["package"]["relationships"][0]["kind"] = json!(format!("{REL}/image"));
                }
                "image-kind" => {
                    source["package"]["relationships"][1]["kind"] = json!(format!("{REL}/package"));
                }
                "missing" => source["package"]["relationships"][1]["id"] = json!("renamed"),
                _ => {
                    let xml = source["objectXml"].as_str().expect("source Word object");
                    source["objectXml"] = json!(xml.replace(
                        r#"r:id="file""#,
                        r#"xmlns:s="http://purl.oclc.org/ooxml/officeDocument/relationships" r:id="file" s:id="file""#,
                    ));
                }
            }
            assert!(
                office_writer::export_docx_bytes(&model.to_string()).is_err(),
                "{invalid} must fail before rebinding the story (native-only={retained})"
            );
        }
    }
}
