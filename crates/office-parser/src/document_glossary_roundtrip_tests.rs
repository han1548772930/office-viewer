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

fn related_xml(bytes: &[u8], owner: &str, kind: &str) -> String {
    let relationships = text_part(bytes, &opc::relationship_part(owner));
    let relationships = opc::relationships(&relationships).expect("valid resource relationships");
    let link = relationships
        .iter()
        .find(|link| opc::relationship_is(&link.kind, kind))
        .expect("glossary must link its resource");
    let target = opc::resolve_target(owner, &link.target).expect("resource target resolves");
    text_part(bytes, &target)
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
        relationships.contains("Target=\"/word/media/"),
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
        "figure"
    );
    let picture = &projected["glossaryEntries"][1]["blocks"][1]["details"];
    assert_eq!(picture["kind"], "image");
    assert!(picture["imageUrl"].as_str().unwrap().starts_with("data:image/"));
    assert_eq!(picture["presentation"]["assets"][0]["embeddedAssetAvailable"], true);
    let mut archive = ZipArchive::new(Cursor::new(&bytes)).unwrap();
    let mut actual_image = Vec::new();
    archive.by_name(picture["asset"].as_str().unwrap()).unwrap().read_to_end(&mut actual_image).unwrap();
    let image_source = model["metadata"]["documentGlossaryEntries"][1]["blocks"][1]["metadata"]["image"]["src"].as_str().unwrap();
    assert_eq!(actual_image, opc::decode_resource(image_source.split_once(',').unwrap().1).unwrap());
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

#[test]
fn independent_glossary_styles_and_numbering_survive_mixed_authoring() {
    let mut model = model();
    let native_body = format!(
        r#"<w:glossaryDocument xmlns:w="{WORD_NAMESPACE}">
        <w:docParts><w:docPart><w:docPartPr><w:name w:val="Native"/></w:docPartPr><w:docPartBody>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
        <w:r><w:t>Roman item</w:t></w:r></w:p></w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>"#
    );
    let native_styles = format!(
        r#"<w:styles xmlns:w="{WORD_NAMESPACE}">
        <w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:name w:val="Library Normal"/><w:rPr><w:color w:val="9A3456"/></w:rPr></w:style>
        <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="Library Heading"/><w:basedOn w:val="Normal"/></w:style>
        </w:styles>"#
    );
    let native_numbering = format!(
        r#"<w:numbering xmlns:w="{WORD_NAMESPACE}"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0">
        <w:start w:val="4"/><w:numFmt w:val="upperRoman"/><w:lvlText w:val="%1."/></w:lvl>
        </w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>"#
    );
    let parts = model["metadata"]["source"]["nativeGlossary"]["parts"]
        .as_array_mut()
        .expect("native fixture parts");
    parts[0]["dataBase64"] = json!(opc::encode_resource(native_body.as_bytes()));
    parts[0]["relationships"].as_array_mut().expect("fixture relationships").push(json!({
        "id": "catalogNumbering", "kind": format!("{REL}/numbering"), "target": "numbering.xml", "external": false
    }));
    parts[1]["dataBase64"] = json!(opc::encode_resource(native_styles.as_bytes()));
    parts.push(json!({
        "partName": "word/source/numbering.xml",
        "contentType": "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
        "dataBase64": opc::encode_resource(native_numbering.as_bytes()),
    }));
    model["metadata"]["documentGlossaryModified"] = json!(true);
    model["metadata"]["documentGlossaryNativeIndices"] = json!([0]);
    model["metadata"]["documentGlossaryEntries"] = json!([
        { "id": "native", "nativeIndex": 0, "name": "Native" },
        { "id": "author", "name": "Author", "blocks": [
            { "id": "author-title", "type": "heading", "level": 1, "runs": [{ "text": "Authored heading" }] },
            { "id": "author-list", "type": "numbered", "level": 0, "list": { "id": "author-number", "preset": "ORDER_LIST" }, "runs": [{ "text": "Decimal item" }] }
        ] }
    ]);
    let bytes = export(&model);
    let owner = "word/glossary/document.xml";
    let native = text_part(&bytes, owner);
    assert!(
        native.contains(r#"<w:pStyle w:val="Heading1""#),
        "the original heading must keep its ID"
    );
    assert!(
        native.contains(r#"<w:pStyle w:val="OfficeGlossaryStyle"#),
        "the authored heading must bind to a separate style"
    );
    let styles = related_xml(&bytes, owner, "styles");
    assert!(
        styles.contains("9A3456"),
        "the original style color must survive"
    );
    assert!(
        styles.contains(r#"w:styleId="OfficeGlossaryStyle"#),
        "the separate author style must be physically declared"
    );
    let reopened = read(&bytes);
    let native_list = &reopened["glossaryEntries"][0]["blocks"][0];
    let author_list = &reopened["glossaryEntries"][1]["blocks"][1];
    assert_eq!(native_list["details"]["numbering"]["numId"], 1);
    let author_id = author_list["details"]["numbering"]["numId"]
        .as_i64()
        .expect("author list still numbered");
    assert_ne!(
        author_id, 1,
        "the new paragraph needs its own numbering instance"
    );
    let definitions = &reopened["glossaryNumberingDefinitions"];
    let levels = |id: i64| {
        let instance = definitions["instances"]
            .as_array()
            .expect("numbering instances")
            .iter()
            .find(|value| value["numId"] == id)
            .expect("paragraph numbering instance declared");
        let abstract_definition = definitions["abstracts"]
            .as_array()
            .expect("abstract numbering definitions")
            .iter()
            .find(|value| value["abstractNumId"] == instance["abstractNumId"])
            .expect("related abstract definition declared");
        &abstract_definition["levels"][0]
    };
    assert_eq!(levels(1)["format"], "upperRoman");
    assert_eq!(levels(1)["start"], 4);
    assert_eq!(levels(author_id)["format"], "decimal");

    model["metadata"]["source"]["nativeGlossary"] = reopened["nativeGlossary"].clone();
    model["metadata"]["documentGlossaryModified"] = json!(false);
    let again = export(&model);
    assert_eq!(text_part(&again, owner), native);
    assert_eq!(
        read(&again)["glossaryNumberingDefinitions"],
        definitions.clone()
    );
}

#[test]
fn a_glossary_owned_field_reopens_with_its_range_and_authored_identity() {
    let mut model = model();
    let native = format!(
        r#"<w:glossaryDocument xmlns:w="{WORD_NAMESPACE}"><w:docParts><w:docPart><w:docPartPr>
        <w:name w:val="Page field"/></w:docPartPr><w:docPartBody><w:p><w:r><w:t>😀</w:t></w:r>
        <w:fldSimple w:instr=" PAGE " w:fldLock="1"><w:r><w:t>12</w:t></w:r></w:fldSimple>
        <w:r><w:t>items</w:t></w:r></w:p></w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>"#
    );
    model["metadata"]["source"]["nativeGlossary"]["parts"][0]["dataBase64"] =
        json!(opc::encode_resource(native.as_bytes()));
    model["metadata"]["documentGlossaryModified"] = json!(true);
    model["metadata"]["documentGlossaryNativeIndices"] = json!([0]);
    model["metadata"]["documentGlossaryEntries"] = json!([
        { "id": "native", "nativeIndex": 0, "name": "Page field" },
        { "id": "author", "name": "Dated part", "blocks": [{
            "type": "paragraph", "id": "author-field-paragraph", "runs": [{ "text": "🙂2026 remainder" }],
            "metadata": { "documentTextFields": { "version": 1, "fields": [{
                "id": "日期-部件", "field": "DATE", "instruction": r#"DATE \@ "yyyy""#,
                "startOffset": 2, "endOffset": 6, "locked": true
            }] } }
        }] }
    ]);
    let bytes = export(&model);
    let body = text_part(&bytes, "word/glossary/document.xml");
    assert!(
        body.contains("<w:fldSimple"),
        "the retained owner's field must remain native"
    );
    assert!(
        body.contains("w:fldCharType=\"begin\""),
        "the authored part must contain an actual complex field"
    );
    let reopened = read(&bytes);
    let native_block = &reopened["glossaryEntries"][0]["blocks"][0];
    assert_eq!(native_block["content"], "😀12items");
    let native_field = &native_block["details"]["documentTextFields"]["fields"][0];
    assert_eq!(native_field["field"], "PAGE");
    assert_eq!(native_field["cachedResult"], "12");
    assert_eq!(native_field["startOffset"], 2);
    assert_eq!(native_field["endOffset"], 4);
    assert_eq!(native_field["locked"], true);
    let authored =
        &reopened["glossaryEntries"][1]["blocks"][0]["details"]["documentTextFields"]["fields"][0];
    assert_eq!(authored["id"], "日期-部件");
    assert_eq!(authored["field"], "DATE");
    assert_eq!(authored["cachedResult"], "2026");
    assert_eq!(authored["startOffset"], 2);
    assert_eq!(authored["endOffset"], 6);
}

#[test]
fn inherited_numbering_remains_in_the_catalog_after_main_list_removal() {
    let mut model = model();
    let inherited = format!(
        r#"<w:glossaryDocument xmlns:w="{WORD_NAMESPACE}"><w:docParts><w:docPart><w:docPartPr>
        <w:name w:val="Inherited list"/></w:docPartPr><w:docPartBody>
        <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
        <w:r><w:t>Archived item</w:t></w:r></w:p></w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>"#
    );
    model["metadata"]["source"]["nativeGlossary"]["parts"][0]["dataBase64"] =
        json!(opc::encode_resource(inherited.as_bytes()));
    model["blocks"].as_array_mut().expect("fixture main story").push(json!({
        "id": "main-list", "type": "numbered", "list": { "id": "main-number", "preset": "ORDER_LIST" },
        "runs": [{"text":"Main list"}]
    }));
    let first_bytes = export(&model);
    let first = read(&first_bytes);
    assert_eq!(
        first["glossaryNumberingDefinitions"]["instances"][0]["numId"],
        1
    );
    model["metadata"]["source"]["nativeGlossary"] = first["nativeGlossary"].clone();
    model["blocks"]
        .as_array_mut()
        .expect("fixture main story")
        .pop();
    let second_bytes = export(&model);
    let links = text_part(&second_bytes, "word/glossary/_rels/document.xml.rels");
    assert!(
        links.contains("rIdOfficeInheritedGlossarynumbering"),
        "the building blocks own the inherited numbering"
    );
    let second = read(&second_bytes);
    assert_eq!(
        first["glossaryNumberingDefinitions"],
        second["glossaryNumberingDefinitions"]
    );
    assert_eq!(
        second["glossaryEntries"][0]["blocks"][0]["details"]["numbering"]["numId"],
        1
    );
}

#[test]
fn an_authored_field_keeps_its_document_theme_within_a_different_catalog_theme() {
    let mut model = model();
    const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
    let theme = |color: &str, font: &str| {
        format!(
            r#"<a:theme xmlns:a="{DRAWING}"><a:themeElements><a:clrScheme><a:accent1><a:srgbClr val="{color}"/></a:accent1></a:clrScheme>
        <a:fontScheme><a:minorFont><a:latin typeface="{font}"/><a:ea typeface=""/><a:font script="Hans" typeface="Body CJK"/></a:minorFont>
        </a:fontScheme></a:themeElements></a:theme>"#
        )
    };
    let catalog = theme("000080", "Library font");
    let parts = model["metadata"]["source"]["nativeGlossary"]["parts"]
        .as_array_mut()
        .expect("fixture parts");
    parts[0]["relationships"].as_array_mut().expect("fixture relationships").push(json!({
        "id": "catalogTheme", "kind": format!("{REL}/theme"), "target": "theme.xml", "external": false
    }));
    parts.push(json!({
        "partName": "word/source/theme.xml", "contentType": "application/vnd.openxmlformats-officedocument.theme+xml",
        "dataBase64": opc::encode_resource(catalog.as_bytes())
    }));
    model["metadata"]["source"]["officeSource"] = json!({ "version": 1,
        "styles": { "partName": "word/styles.xml", "xml": format!(r#"<w:styles xmlns:w="{WORD_NAMESPACE}"/>"#) },
        "theme": { "partName": "word/theme/theme1.xml", "xml": theme("FF0000", "Body font") }
    });
    model["metadata"]["documentGlossaryModified"] = json!(true);
    model["metadata"]["documentGlossaryNativeIndices"] = json!([0]);
    model["metadata"]["documentGlossaryEntries"] = json!([
        { "id": "native", "nativeIndex": 0, "name": "Acme terms" },
        { "id": "new", "name": "Page entry", "blocks": [{
            "id": "themed-entry", "type": "paragraph", "runs": [{"text":"3"}],
            "metadata": { "documentTextFields": { "version": 1, "fields": [{
                "id": "theme-field", "field": "PAGE", "instruction": "PAGE", "startOffset": 0, "endOffset": 1,
                "metadata": { "source": { "instruction": "PAGE", "instructionXml":
                    r#"<w:r><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia"/><w:color w:themeColor="accent1" w:themeTint="80"/><w:lang w:val="zh-CN"/></w:rPr><w:instrText>PAGE</w:instrText></w:r>"#
                } }
            }] } }
        }] }
    ]);
    let bytes = export(&model);
    let owner = "word/glossary/document.xml";
    assert_eq!(related_xml(&bytes, owner, "theme"), catalog);
    let glossary = text_part(&bytes, owner);
    assert!(
        glossary.contains(r#"w:ascii="Body font""#),
        "the author field uses the source font"
    );
    assert!(
        glossary.contains(r#"w:eastAsia="Body CJK""#),
        "the materialized East Asian font uses the source language"
    );
    assert!(
        glossary.contains(r#"w:val="FF7F7F""#),
        "the red theme color keeps its tint after moving to the blue theme"
    );
    assert!(
        !glossary.contains(r#"w:themeColor="accent1""#),
        "only concrete author properties reach the independent theme"
    );
    let field = &read(&bytes)["glossaryEntries"][1]["blocks"][0]["details"]["documentTextFields"]["fields"]
        [0];
    assert_eq!(field["id"], "theme-field");
    assert_eq!(field["cachedResult"], "3");
}

#[test]
fn nested_catalog_field_code_is_preserved_when_the_visible_result_is_edited() {
    let mut model = model();
    let native = format!(
        r#"<w:glossaryDocument xmlns:w="{WORD_NAMESPACE}"><w:docParts><w:docPart><w:docPartPr>
        <w:name w:val="Conditional field"/></w:docPartPr><w:docPartBody><w:p>
        <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
        <w:r><w:instrText xml:space="preserve"> = 1 "One" "Other" </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>One</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
        </w:p></w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>"#
    );
    model["metadata"]["source"]["nativeGlossary"]["parts"][0]["dataBase64"] =
        json!(opc::encode_resource(native.as_bytes()));
    let loaded = read(&export(&model));
    let fields =
        loaded["glossaryEntries"][0]["blocks"][0]["details"]["documentTextFields"]["fields"]
            .as_array()
            .expect("native conditional field visible result");
    assert_eq!(fields.len(), 1);
    let mut field = fields[0].clone();
    assert_eq!(field["field"], "IF");
    assert_eq!(field["cachedResult"], "One");
    assert_eq!(field["endOffset"], 3);
    let code = field["metadata"]["source"]["instructionXml"]
        .as_str()
        .expect("retained nested packet");
    assert!(
        code.contains("PAGE") && code.contains(r#"w:fldCharType="begin""#),
        "the nested field remains inside the native code"
    );
    field["id"] = json!("edited-conditional");
    field["endOffset"] = json!(4);
    model["metadata"]["documentGlossaryModified"] = json!(true);
    model["metadata"]["documentGlossaryNativeIndices"] = json!([0]);
    model["metadata"]["documentGlossaryEntries"] = json!([
        { "id": "native", "nativeIndex": 0, "name": "Conditional field" },
        { "id": "author", "name": "Edited result", "blocks": [{
            "id":"edited", "type":"paragraph", "runs":[{"text":"Next"}],
            "metadata": { "documentTextFields": { "version": 1, "fields": [field] } }
        }] }
    ]);
    let edited = read(&export(&model));
    let field =
        &edited["glossaryEntries"][1]["blocks"][0]["details"]["documentTextFields"]["fields"][0];
    assert_eq!(field["id"], "edited-conditional");
    assert_eq!(field["field"], "IF");
    assert_eq!(field["cachedResult"], "Next");
    assert!(
        field["metadata"]["source"]["instructionXml"]
            .as_str()
            .is_some_and(|code| code.contains("PAGE")),
        "the nested source is still native after editing the visible result"
    );
}
