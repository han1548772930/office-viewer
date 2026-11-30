//! Native glossary relationship, rich body and content-control roundtrips.

use std::io::{Cursor, Read};

use office_io_common::{
    document_content_controls::{GLOSSARY_CONTENT_TYPE, GLOSSARY_RELATIONSHIP, WORD_NAMESPACE},
    document_custom_xml as opc,
};
use serde_json::{Value, json};
use zip::ZipArchive;

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn model() -> Value {
    let body = format!(
        r#"<w:glossaryDocument xmlns:w="{WORD_NAMESPACE}" xmlns:r="{REL}"><w:docParts><w:docPart>
<w:docPartPr><w:name w:val="Acme terms"/><w:category><w:name w:val="General"/><w:gallery w:val="docParts"/></w:category></w:docPartPr>
<w:docPartBody><w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Terms 😀 </w:t></w:r><w:hyperlink r:id="catalogLink"><w:r><w:t>Details</w:t></w:r></w:hyperlink></w:p></w:docPartBody>
</w:docPart></w:docParts></w:glossaryDocument>"#
    );
    json!({
        "kind": "document", "id": "glossary-test", "name": "Glossary",
        "blocks": [{ "id": "body", "type": "paragraph", "runs": [{ "text": "Pick" }] }],
        "contentControls": [{
            "id": "catalog", "type": "docPartObj", "blockId": "body", "startOffset": 0, "endOffset": 4,
            "docPart": { "nativeKind": "list", "gallery": "Quick Parts", "category": "General", "unique": false }
        }],
        "metadata": { "source": { "nativeGlossary": {
            "version": 1, "ownerPart": "word/document.xml",
            "relationships": [{ "id": "glossary", "kind": GLOSSARY_RELATIONSHIP, "target": "source/parts.xml", "external": false }],
            "parts": [
                { "partName": "word/source/parts.xml", "contentType": GLOSSARY_CONTENT_TYPE,
                  "dataBase64": opc::encode_resource(body.as_bytes()), "relationships": [
                    { "id": "catalogLink", "kind": format!("{REL}/hyperlink"), "target": "https://example.test/catalog", "external": true },
                    { "id": "catalogStyles", "kind": format!("{REL}/styles"), "target": "styles.xml", "external": false }
                ] },
                { "partName": "word/source/styles.xml", "contentType": "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
                  "dataBase64": opc::encode_resource(format!(r#"<w:styles xmlns:w="{WORD_NAMESPACE}"/>"#).as_bytes()) }
            ]
        } } }
    })
}

fn text_part(bytes: &[u8], name: &str) -> String {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).expect("generated package must be a ZIP");
    let mut xml = String::new();
    archive
        .by_name(name)
        .expect("declared Word part must exist")
        .read_to_string(&mut xml)
        .expect("fixture XML is valid UTF-8");
    xml
}

fn export(model: &Value) -> Vec<u8> {
    office_writer::export_docx_bytes(&model.to_string())
        .expect("DOCX glossary fixture must export")
        .0
}

fn read(bytes: &[u8]) -> Value {
    let parsed = crate::parser::parse_office_bytes(bytes, "glossary.docx")
        .expect("the actual DOCX glossary must reopen");
    serde_json::to_value(parsed).expect("parser envelope must serialize")["payload"]["data"].clone()
}

#[test]
fn glossary_parts_and_editable_entries_survive_second_export() {
    let mut model = model();
    let bytes = export(&model);
    let body = text_part(&bytes, "word/document.xml");
    assert!(
        body.contains("<w:docPartList>"),
        "the native list SDT must appear in the main story"
    );
    assert!(
        !body.contains("<w:docPartObj>"),
        "the two native Word SDT kinds must remain distinct"
    );
    let glossary = text_part(&bytes, "word/glossary/document.xml");
    assert!(
        glossary.contains("Terms 😀"),
        "the actual catalog story must retain Unicode"
    );
    let package_links = text_part(&bytes, "word/glossary/_rels/document.xml.rels");
    assert!(
        package_links.contains("catalogLink"),
        "the original glossary-local hyperlink ID must remain valid"
    );
    assert!(
        package_links.contains("catalogStyles"),
        "the glossary's implicit style dependency must survive"
    );

    let reopened = read(&bytes);
    let entry = &reopened["glossaryEntries"][0];
    assert_eq!(entry["name"], "Acme terms");
    assert_eq!(entry["gallery"], "docParts");
    assert_eq!(entry["category"], "General");
    assert_eq!(entry["blocks"][0]["content"], "Terms 😀 Details");
    assert_eq!(
        reopened["nativeContentControls"][0]["properties"]["docPart"]["nativeKind"],
        "list"
    );
    model["metadata"]["source"]["nativeGlossary"] = reopened["nativeGlossary"].clone();
    let again = export(&model);
    assert_eq!(text_part(&again, "word/glossary/document.xml"), glossary);
    assert_eq!(read(&again)["glossaryEntries"], reopened["glossaryEntries"]);
}

#[test]
fn glossary_rejects_a_missing_or_misidentified_native_root() {
    let mut model = model();
    model["metadata"]["source"]["nativeGlossary"]["parts"][0]["contentType"] =
        json!("application/xml");
    let error = office_writer::export_docx_bytes(&model.to_string())
        .expect_err("invalid glossary type must not produce a broken Word file");
    assert!(
        error.to_string().contains("Word glossary XML"),
        "the error must identify the bad existing glossary: {error}"
    );
}

#[test]
fn authored_library_entries_and_native_gallery_edits_are_written_as_word_parts() {
    let mut model = model();
    let metadata = model["metadata"].as_object_mut().expect("fixture metadata");
    metadata.insert("documentGlossaryModified".into(), json!(true));
    metadata.insert("documentGlossaryNativeIndices".into(), json!([0]));
    metadata.insert("documentGlossaryEntries".into(), json!([
        { "id": "old", "nativeIndex": 0, "name": "Renamed terms" },
        { "id": "author", "name": "Terms table", "gallery": "Quick Parts", "category": "General", "blocks": [{
            "type": "table", "id": "catalog-table", "runs": [], "metadata": { "table": {
                "rows": [{ "id": "catalog-row", "cells": [{
                    "id": "catalog-cell", "rowSpan": 1, "colSpan": 1,
                    "blocks": [{ "id": "catalog-text", "type": "paragraph", "runs": [{ "text": "Formatted table", "bold": true }] }]
                }] }]
            } }
        }, {
            "type": "image", "id": "catalog-image", "runs": [],
            "metadata": { "image": {
                "src": "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jD3EAAAAASUVORK5CYII=",
                "alt": "Catalog pixel", "width": 16, "height": 16
            } }
        }, {
            "type": "paragraph", "id": "catalog-formula", "runs": [{
                "text": "\u{fffc}", "metadata": { "latexFormula": {
                    "version": 1, "latex": r"\sqrt{2}", "mode": "inline", "mathml": {
                        "version": 1, "engine": "mathjax", "engineVersion": "4.1.3", "source": r"\sqrt{2}", "mode": "inline",
                        "xml": r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><msqrt><mn>2</mn></msqrt></math>"#
                    }
                } }
            }]
        }] }
    ]));
    let bytes = export(&model);
    let actual = text_part(&bytes, "word/glossary/document.xml");
    assert!(
        actual.contains("Renamed terms"),
        "rename must update the existing native part"
    );
    assert!(
        actual.contains("<w:tbl"),
        "authored blocks must include a real native table"
    );
    let relationships = text_part(&bytes, "word/glossary/_rels/document.xml.rels");
    assert!(
        relationships.contains("Target=\"/word/media/image"),
        "glossary media must point to the actual package image from its nested owner"
    );
    let projected = read(&bytes);
    assert_eq!(projected["glossaryEntries"][0]["name"], "Renamed terms");
    assert_eq!(
        projected["glossaryEntries"][1]["blocks"][0]["type"],
        "table"
    );
    assert_eq!(
        projected["glossaryEntries"][1]["blocks"][1]["type"],
        "image"
    );
    assert!(
        projected["glossaryEntries"][1]["blocks"][2]
            .to_string()
            .contains("documentMathRef"),
        "a native building-block equation must reopen as an editable formula atom"
    );
    model["metadata"]["documentGlossaryEntries"]
        .as_array_mut()
        .expect("edited entries")
        .remove(0);
    let next = read(&export(&model));
    assert_eq!(
        next["glossaryEntries"]
            .as_array()
            .expect("remaining entries")
            .len(),
        1
    );
    assert_eq!(next["glossaryEntries"][0]["name"], "Terms table");
}
