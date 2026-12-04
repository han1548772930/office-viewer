//! Deferred mail-merge DOCX source/field roundtrip contracts. Not yet executed.

use std::io::{Cursor, Read};

use serde_json::{Value, json};
use zip::ZipArchive;

use crate::parser;

const STORE_ID: &str = "{6563A310-37A3-4DF1-9E41-91F314508D46}";

fn template() -> Value {
    json!({ "kind": "document", "name": "merge-template", "blocks": [{
        "id": "p", "type": "paragraph", "runs": [{ "text": "Dear «Name»!" }],
        "metadata": { "documentTextFields": { "version": 1, "fields": [{
            "id": "name", "field": "MERGEFIELD", "instruction": "MERGEFIELD Name",
            "startOffset": 5, "endOffset": 11, "cachedResult": "«Name»"
        }] } }
    }], "customXmlParts": [{
        "partName": "customXml/office-mail-merge.xml", "storeItemID": STORE_ID,
        "xml": "<mailMerge xmlns=\"urn:office-studio:mail-merge:1\"><data>{\"version\":1,\"fields\":[\"Name\"],\"records\":[[\"Mira &amp;😀&lt;\"],[\"\"]]}</data></mailMerge>"
    }] })
}

fn export(model: &Value) -> Vec<u8> {
    office_writer::export_docx_bytes(&model.to_string())
        .expect("mail merge fixture must use the real DOCX writer")
        .0
}

fn reopen(bytes: &[u8]) -> Value {
    let result = parser::parse_office_bytes(bytes, "mail-merge.docx")
        .expect("mail merge package must use the real DOCX parser");
    serde_json::to_value(result).expect("parser envelope serializes")["payload"]["data"].clone()
}

fn document_xml(bytes: &[u8]) -> String {
    let mut zip = ZipArchive::new(Cursor::new(bytes)).expect("DOCX is a ZIP");
    let mut xml = String::new();
    zip.by_name("word/document.xml")
        .expect("main document part exists")
        .read_to_string(&mut xml)
        .expect("main document XML is UTF-8");
    xml
}

#[test]
fn template_reopens_native_mergefield_and_real_recipient_custom_xml() {
    let source = template();
    let bytes = export(&source);
    let data = reopen(&bytes);
    let blocks = data["blocks"]
        .as_array()
        .expect("parser returns document blocks");
    let paragraph = blocks
        .iter()
        .find(|block| block["details"]["kind"] == "paragraph")
        .expect("letter paragraph reopens");
    let field = &paragraph["details"]["documentTextFields"]["fields"][0];
    assert_eq!(field["field"], "MERGEFIELD");
    assert_eq!(field["instruction"], "MERGEFIELD Name");
    assert_eq!(field["cachedResult"], "«Name»");
    let stores = data["customXmlParts"]
        .as_array()
        .expect("real custom XML parts reopen");
    let store = stores
        .iter()
        .find(|part| part["storeItemID"] == STORE_ID)
        .expect("writer-generated item properties retain the recipient store identity");
    assert_eq!(store["xml"], source["customXmlParts"][0]["xml"]);
    assert!(
        store["propertiesPartName"].as_str().is_some(),
        "a customXmlProps relationship must exist without caller-supplied itemProps"
    );
    assert!(
        document_xml(&bytes).contains("MERGEFIELD Name"),
        "the merge instruction must be written in native Word fields"
    );
}

#[test]
fn materialized_recipient_output_has_plain_text_and_no_recipient_store() {
    let mut model = template();
    model["blocks"][0]["runs"] = json!([{ "text": "Dear Mira &😀<!" }]);
    model["blocks"][0]["metadata"]["documentTextFields"]["fields"] = json!([]);
    model["customXmlParts"] = json!([]);
    let bytes = export(&model);
    let xml = document_xml(&bytes);
    assert!(
        !xml.contains("MERGEFIELD"),
        "materialized output must not restore the original merge instruction"
    );
    let data = reopen(&bytes);
    assert!(
        data["customXmlParts"]
            .as_array()
            .is_none_or(|parts| !parts.iter().any(|part| part["storeItemID"] == STORE_ID)),
        "output packages must not disclose the complete recipient database"
    );
    let blocks = data["blocks"]
        .as_array()
        .expect("output document blocks reopen");
    assert!(
        blocks
            .iter()
            .any(|block| block["content"] == "Dear Mira &😀<!"),
        "Unicode and XML punctuation in a recipient value must survive native output"
    );
}

fn connection() -> Value {
    json!({ "version": 1, "sourceXml": concat!(
        "<w:mailMerge xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" ",
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:x=\"urn:author\" x:keep=\"yes\">",
        "<w:mainDocumentType w:val=\"formLetters\"/><w:dataType w:val=\"native\"/>",
        "<w:query w:val=\"SELECT * FROM [Sheet1$]\"/><w:dataSource r:id=\"data\"/>",
        "<w:odso><w:table w:val=\"Sheet1$\"/><w:recipientData r:id=\"selection\"/></w:odso>",
        "<x:future x:value=\"retained\"/></w:mailMerge>"
    ), "package": { "version": 1, "ownerPart": "word/settings.xml", "relationships": [
        { "id": "data", "kind": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/mailMergeSource", "target": "https://example.test/recipients.xlsx", "external": true },
        { "id": "selection", "kind": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/recipientData", "target": "recipient.xml", "external": false }
    ], "parts": [{ "partName": "word/recipient.xml",
        "contentType": "application/vnd.openxmlformats-officedocument.wordprocessingml.mailMergeRecipientData+xml",
        "dataBase64": office_io_common::document_custom_xml::encode_resource(b"<w:recipients xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"/>")
    }] } })
}

#[test]
fn native_connection_retains_external_source_unknown_xml_and_internal_recipient_parts() {
    let mut model = template();
    model["metadata"] = json!({ "documentMailMergeConnection": connection() });
    let first = reopen(&export(&model));
    let source = &first["documentMailMergeConnection"];
    let xml = source["sourceXml"]
        .as_str()
        .expect("native connection is parsed");
    assert!(
        xml.contains("SELECT * FROM [Sheet1$]"),
        "native selection query is retained"
    );
    assert!(
        xml.contains("urn:author") && xml.contains("retained"),
        "unknown native extensions survive"
    );
    let relationships = source["package"]["relationships"]
        .as_array()
        .expect("settings relations reopen");
    assert!(
        relationships
            .iter()
            .any(|relation| relation["external"] == true
                && relation["target"] == "https://example.test/recipients.xlsx"),
        "external sources are retained without fetching them"
    );
    assert_eq!(
        source["package"]["parts"]
            .as_array()
            .expect("internal resources reopen")
            .len(),
        1
    );
    model["metadata"]["documentMailMergeConnection"] = source.clone();
    let second = reopen(&export(&model));
    assert_eq!(
        second["documentMailMergeConnection"], *source,
        "repeated save must not nest dependency paths or change relationship identity"
    );
}

#[test]
fn dangling_native_connection_is_rejected_before_a_package_is_returned() {
    let mut source = connection();
    source["package"]["parts"] = json!([]);
    let mut model = template();
    model["metadata"] = json!({ "documentMailMergeConnection": source });
    assert!(
        office_writer::export_docx_bytes(&model.to_string()).is_err(),
        "dangling native data relationships cannot be silently omitted"
    );
}

#[test]
fn duplicate_native_mail_merge_settings_are_not_arbitrarily_selected() {
    let settings = "<w:settings xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:mailMerge/><w:mailMerge/></w:settings>";
    assert!(
        office_io_common::document_mail_merge::from_settings(settings).is_err(),
        "multiple connection definitions are ambiguous"
    );
}
