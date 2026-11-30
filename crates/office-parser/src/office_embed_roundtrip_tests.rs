//! DOCX and XLSX author anchor carrier contracts in actual Office packages.

use std::io::{Cursor, Read};

use office_io_common::document_custom_xml;
use office_io_common::office_embed::{BOOKMARK_PREFIX, DOCX_PART, DOCX_RELATIONSHIP, NAMESPACE};
use serde_json::{Value, json};
use zip::ZipArchive;

use crate::parser;

fn text_part(bytes: &[u8], name: &str) -> String {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).expect("generated package is ZIP");
    let mut text = String::new();
    archive
        .by_name(name)
        .expect("generated package includes the related part")
        .read_to_string(&mut text)
        .expect("the part is UTF-8 XML");
    text
}

fn parsed(bytes: &[u8], file_name: &str) -> Value {
    let envelope = parser::parse_office_bytes(bytes, file_name).expect("Office file reopens");
    serde_json::to_value(envelope).expect("DTO serializes")["payload"]["data"].clone()
}

#[test]
fn document_embedding_uses_an_internal_relationship_and_a_native_paragraph_bookmark() {
    let anchor = json!({"version":1, "embeddingId":"关系😀", "childId":"book<&",
        "parentUnitId":"source-parent", "displayTarget":{"subUnitId":"worksheet<&"}});
    let document = json!({
        "kind":"document", "id":"reference-doc", "name":"Embedded",
        "blocks":[
            {"id":"before","type":"paragraph","runs":[{"text":"Before"}]},
            {"id":"embed","type":"paragraph","runs":[{"text":"Shared workbook"}],
             "metadata":{"officeEmbeddedDocBlock":anchor}},
            {"id":"after","type":"paragraph","runs":[{"text":"After"}]}
        ]
    });
    let (bytes, _) = office_writer::export_docx_bytes(&document.to_string()).expect("DOCX exports");
    let relationships = text_part(&bytes, "word/_rels/document.xml.rels");
    assert!(
        relationships.contains(DOCX_RELATIONSHIP),
        "main story owns the anchor registry"
    );
    assert!(
        text_part(&bytes, DOCX_PART).contains("book&lt;&amp;"),
        "XML attributes are escaped"
    );
    let payload = parsed(&bytes, "embedded.docx");
    let bookmark = payload["blocks"]
        .as_array()
        .expect("body blocks loaded")
        .iter()
        .filter_map(|block| block["details"]["bookmarks"].as_array())
        .flatten()
        .filter_map(|bookmark| bookmark["name"].as_str())
        .find(|name| name.starts_with(BOOKMARK_PREFIX))
        .expect("live paragraph retains its bookmark");
    assert_eq!(payload["nativeEmbeddingAnchors"][bookmark], anchor);
}

#[test]
fn worksheet_tab_uses_local_names_and_the_drawing_has_an_independent_native_extension() {
    let sheet_anchor = json!({"version":1, "embeddingId":"账".repeat(55), "childId":"doc"});
    let drawing_anchor = json!({"version":1, "embeddingId":"floating", "childId":"doc"});
    let workbook = json!({
        "kind":"workbook", "id":"parent", "name":"Embedded",
        "sheets":[
            {"id":"grid","name":"Grid","shapes":[{
                "id":"embed","sheetId":"grid","name":"Embedded document",
                "geometry":{"width":120,"height":80,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":32,"f":48}},
                "source":{"kind":"preset","preset":"roundRect"},
                "metadata":{"officeEmbeddedSheetDrawing":drawing_anchor}
            }]},
            {"id":"tab","name":"Tab","metadata":{"officeEmbeddedSheetTab":sheet_anchor}}
        ]
    });
    let (bytes, _) = office_writer::export_xlsx_bytes(&workbook.to_string()).expect("XLSX exports");
    let drawing = text_part(&bytes, "xl/drawings/drawing1.xml");
    assert!(
        drawing.contains(NAMESPACE),
        "independent DrawingML anchor identifies the embed"
    );
    let payload = parsed(&bytes, "embedded.xlsx");
    let mut chunks = payload["localDefinedNames"]
        .as_array()
        .expect("worksheets have local names")
        .iter()
        .filter(|entry| entry["sheet"] == "Tab")
        .collect::<Vec<_>>();
    chunks.sort_by(|left, right| left["name"].as_str().cmp(&right["name"].as_str()));
    assert!(
        chunks.len() >= 2,
        "large UTF-8 anchors are split into valid formula lengths"
    );
    let encoded = chunks
        .iter()
        .map(|entry| {
            entry["refersTo"]
                .as_str()
                .expect("local name is a string formula")
                .trim_start_matches('=')
                .trim_matches('"')
        })
        .collect::<String>();
    let anchor: Value = serde_json::from_slice(
        &document_custom_xml::decode_resource(&encoded).expect("valid base64"),
    )
    .expect("anchor serializes as JSON");
    assert_eq!(anchor, sheet_anchor);
    assert_eq!(
        payload["sheets"][0]["shapes"][0]["metadata"]["officeEmbeddedSheetDrawing"],
        drawing_anchor
    );
}
