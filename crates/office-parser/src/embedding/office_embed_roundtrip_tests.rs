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

#[test]
fn pinned_docx_embed_contains_a_real_office_child_and_the_offline_author() {
    let child = json!({"id":"child", "kind":"workbook", "name":"Child", "sheets":[
        {"id":"sheet", "name":"Data", "cells":{"0:0":{"row":0,"col":0,"value":42}}}
    ]});
    let anchor = json!({"version":1,"embeddingId":"pinned","childId":"child",
        "snapshot":{"revision":7,"model":child}});
    let parent = json!({"kind":"document","id":"doc","blocks":[{"id":"embed","type":"paragraph",
        "runs":[{"text":"Embedded"}],"metadata":{"officeEmbeddedDocBlock":anchor}}]});
    let (bytes, _) =
        office_writer::export_docx_bytes(&parent.to_string()).expect("pinned parent exports");
    let registry = parsed(&bytes, "pinned.docx")["nativeEmbeddingAnchors"].clone();
    assert_eq!(
        registry
            .as_object()
            .expect("registry exists")
            .values()
            .next(),
        Some(&anchor)
    );
    let body = text_part(&bytes, "word/document.xml");
    assert!(
        body.contains("o:OLEObject"),
        "Word can activate the embedded native Office package"
    );
    let mut archive = ZipArchive::new(Cursor::new(&bytes)).expect("parent is ZIP");
    let mut data = Vec::new();
    archive
        .by_name("word/embeddings/officeEmbedded1.xlsx")
        .expect("child file is included")
        .read_to_end(&mut data)
        .expect("child bytes are available offline");
    let nested = parsed(&data, "child.xlsx");
    assert_eq!(
        nested["sheets"][0]["cells"][0]["value"].as_f64(),
        Some(42.0)
    );
}

#[test]
fn pinned_sheet_tab_uses_the_related_registry_instead_of_unbounded_formula_chunks() {
    let child = json!({"id":"child","kind":"document","page":{},"blocks":[
        {"id":"text","type":"paragraph","runs":[{"text":"Offline copy"}]}]});
    let anchor = json!({"version":1,"embeddingId":"pinned","childId":"child","snapshot":{"revision":2,"model":child}});
    let parent = json!({"id":"parent","kind":"workbook","sheets":[
        {"id":"tab","name":"Pinned", "metadata":{"officeEmbeddedSheetTab":anchor}}]});
    let (bytes, _) =
        office_writer::export_xlsx_bytes(&parent.to_string()).expect("workbook with copy exports");
    assert_eq!(
        parsed(&bytes, "pinned.xlsx")["nativeEmbeddingAnchors"]["Pinned"],
        anchor
    );
    let mut archive = ZipArchive::new(Cursor::new(&bytes)).expect("parent is ZIP");
    assert!(
        archive
            .by_name("xl/embeddings/officeEmbedded1.docx")
            .is_ok(),
        "Office child is independently readable"
    );
}

#[test]
fn nested_office_snapshots_keep_independent_docx_xlsx_docx_packages() {
    let leaf = json!({"id":"leaf-doc","kind":"document","page":{},"blocks":[
        {"id":"leaf-text","type":"paragraph","runs":[{"text":"Nested offline content 😀"}]}]});
    let inner = json!({"version":1,"embeddingId":"inner","childId":"leaf-doc",
        "snapshot":{"revision":3,"model":leaf}});
    let middle = json!({"id":"middle-book","kind":"workbook","sheets":[
        {"id":"nested-tab","name":"Nested", "metadata":{"officeEmbeddedSheetTab":inner}}]});
    let outer = json!({"version":1,"embeddingId":"outer","childId":"middle-book",
        "snapshot":{"revision":7,"model":middle}});
    let parent = json!({"id":"parent-doc","kind":"document","page":{},"blocks":[{
        "id":"embed","type":"paragraph","runs":[{"text":"Nested workbook"}],
        "metadata":{"officeEmbeddedDocBlock":outer}}]});
    let (bytes, _) =
        office_writer::export_docx_bytes(&parent.to_string()).expect("nested snapshot exports");
    let registry = parsed(&bytes, "parent.docx")["nativeEmbeddingAnchors"].clone();
    assert_eq!(registry.as_object().unwrap().values().next(), Some(&outer));
    let child = {
        let mut archive = ZipArchive::new(Cursor::new(&bytes)).unwrap();
        let mut bytes = Vec::new();
        archive
            .by_name("word/embeddings/officeEmbedded1.xlsx")
            .unwrap()
            .read_to_end(&mut bytes)
            .unwrap();
        bytes
    };
    assert_eq!(
        parsed(&child, "middle.xlsx")["nativeEmbeddingAnchors"]["Nested"],
        inner
    );
    let leaf = {
        let mut archive = ZipArchive::new(Cursor::new(&child)).unwrap();
        let mut bytes = Vec::new();
        archive
            .by_name("xl/embeddings/officeEmbedded1.docx")
            .unwrap()
            .read_to_end(&mut bytes)
            .unwrap();
        bytes
    };
    assert!(text_part(&leaf, "word/document.xml").contains("Nested offline content 😀"));
    assert!(
        parsed(&leaf, "leaf.docx")["blocks"]
            .as_array()
            .is_some_and(|blocks| !blocks.is_empty())
    );
}

#[test]
fn local_resource_sources_modes_and_metadata_roundtrip_across_all_native_hosts() {
    let source = json!({"ref":{"file":{"kind":"self"},
        "unit":{"selector":"child-document","type":"doc"}},"unitType":1,
        "creationConfig":{"locale":"zhCN","renderMode":"modern"}});
    let child = json!({"id":"child-document","kind":"document","page":{},"blocks":[
        {"id":"text","type":"paragraph","runs":[{"text":"Portable current child"}]}]});
    let doc_anchor = json!({"version":1,"embeddingId":"doc-local","childId":"child-document",
        "source":source,"interaction":"readonly","sourceMeta":{"floating":false,"tab":false},
        "snapshot":{"revision":9,"model":child}});
    let parent = json!({"kind":"document","id":"parent-doc","blocks":[
        {"id":"embed","type":"paragraph","runs":[{"text":"Local document"}],
         "metadata":{"officeEmbeddedDocBlock":doc_anchor}}]});
    let (bytes, _) =
        office_writer::export_docx_bytes(&parent.to_string()).expect("local DOCX exports");
    let registry = parsed(&bytes, "local.docx")["nativeEmbeddingAnchors"].clone();
    assert_eq!(
        registry
            .as_object()
            .expect("DOCX registry exists")
            .values()
            .next(),
        Some(&doc_anchor)
    );

    let tab_anchor = json!({"version":1,"embeddingId":"tab-local","childId":"child-document",
        "source":source,"interaction":"interactive",
        "sourceMeta":{"tab":{"enabled":true,"container":"sheet-tab","hideHostFxBar":true}}});
    let floating_anchor = json!({"version":1,"embeddingId":"floating-local","childId":"child-document",
        "source":source,"interaction":"readonly","snapshot":{"revision":9,"model":child},
        "sourceMeta":{"renderHost":"sheets-drawing-dom","verticalWheelMode":"host"}});
    let parent = json!({"kind":"workbook","id":"parent-book","sheets":[
        {"id":"grid","name":"Grid","shapes":[{"id":"embed","sheetId":"grid","name":"Local document",
            "geometry":{"width":240,"height":160,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":32,"f":48}},
            "source":{"kind":"preset","preset":"roundRect"},
            "metadata":{"officeEmbeddedSheetDrawing":floating_anchor}}]},
        {"id":"tab","name":"Local", "metadata":{"officeEmbeddedSheetTab":tab_anchor}}]});
    let (bytes, _) =
        office_writer::export_xlsx_bytes(&parent.to_string()).expect("local XLSX exports");
    let payload = parsed(&bytes, "local.xlsx");
    assert_eq!(payload["nativeEmbeddingAnchors"]["Local"], tab_anchor);
    assert_eq!(
        payload["sheets"][0]["shapes"][0]["metadata"]["officeEmbeddedSheetDrawing"],
        floating_anchor
    );
    assert!(
        payload["localDefinedNames"]
            .as_array()
            .expect("short identity carrier exists")
            .len()
            < 20,
        "source options are kept in the related registry"
    );
}
