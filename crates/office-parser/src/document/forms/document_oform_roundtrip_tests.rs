//! Deferred tests against the production DOCX parser and writer.
use office_io_common::{document_custom_xml::encode_resource, document_drawing_package::REL_NS};
use serde_json::{Value, json};
use std::io::{Cursor, Read, Write};
use zip::{ZipArchive, ZipWriter, write::SimpleFileOptions};

const FIELD: &str = "https://schemas.onlyoffice.com/relationships/oform-fieldMaster";
const USER: &str = "https://schemas.onlyoffice.com/relationships/oform-userMaster";
const USER_PATH: &str = "oform/userMasters/userMaster1.xml";
const MASTER_PATH: &str = "oform/fieldMasters/fieldMaster1.xml";
const USER_XML: &str = "<user><id>saved-user-id</id><name>Anna</name><role>buyer</role></user>";

fn link(id: &str, kind: &str, target: &str) -> Value {
    json!({"id":id, "kind":kind, "target":target, "external":false})
}

fn model(variant: &str, recipient: &str) -> Value {
    let raw = format!(
        r#"<w:sdtPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="{REL_NS}">{variant}</w:sdtPr>"#
    );
    let field = format!(
        r#"<fieldMaster xmlns:r="{REL_NS}" id="field-guid"><users><user r:id="{recipient}"/></users><signRequest><user r:id="rId1"/></signRequest></fieldMaster>"#
    );
    json!({"kind":"document", "blocks":[{"id":"p", "type":"paragraph", "runs":[{"text":"left seed right"}]}],
        "metadata":{"source":{"nativeOformSource":{"version":1,"package":{
            "version":1, "ownerPart":"word/document.xml", "relationships":[link("rId1", FIELD, "../oform/fieldMasters/fieldMaster1.xml")],
            "parts":[{"partName":MASTER_PATH,"contentType":"application/vnd.openxmlformats-package.onlyf-fieldMaster+xml",
                "dataBase64":encode_resource(field.as_bytes()),"relationships":[link("rId1", USER, "../userMasters/userMaster1.xml")]},
                {"partName":USER_PATH,"contentType":"application/vnd.openxmlformats-package.onlyf-userMaster+xml","dataBase64":encode_resource(USER_XML.as_bytes())}]
        }}}}, "contentControls":[{"id":"text", "type":"text", "placement":"inline", "blockId":"p", "startOffset":5, "endOffset":9,
            "value":"seed", "form":{"key":"not-the-role"}, "rawSdtPr":raw, "metadata":{"nativeOformRole":{"role":"stale-cache-role"}}}]})
}

fn export(value: &Value) -> Vec<u8> {
    office_writer::export_docx_bytes(&value.to_string())
        .expect("write native OFORM parts")
        .0
}
fn reopen(bytes: &[u8]) -> Value {
    let document =
        crate::parser::parse_office_bytes(bytes, "role-form.docx").expect("real DOCX parser");
    serde_json::to_value(document).expect("parser envelope serializes")["payload"]["data"].clone()
}
fn xml(bytes: &[u8], part: &str) -> String {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).expect("valid OPC ZIP");
    let mut xml = String::new();
    archive
        .by_name(part)
        .expect("part was preserved")
        .read_to_string(&mut xml)
        .expect("XML is readable");
    xml
}

#[test]
fn role_field_survives_generated_relationship_renumbering_and_reopen() {
    for variant in [
        r#"<w:formPr><w:field r:id="rId1"/></w:formPr>"#,
        r#"<w:oform r:id="rId1"/>"#,
    ] {
        let mut before = model(variant, "rId1");
        let data = reopen(&export(&before));
        let properties = &data["nativeContentControls"][0]["properties"];
        assert_eq!(
            properties["metadata"]["nativeOformRole"]["role"], "buyer",
            "native XML wins over authored cache"
        );
        let raw = properties["rawSdtPr"]
            .as_str()
            .expect("native SDT properties retained");
        assert!(raw.contains("rIdOfficeStudioOform"));
        before["contentControls"][0]["rawSdtPr"] = json!(raw);
        before["metadata"]["source"]["nativeOformSource"] = data["nativeOformSource"].clone();
        before["contentControls"][0]["value"] = json!("sold");
        before["blocks"][0]["runs"][0]["text"] = json!("left sold right");
        let saved = export(&before);
        assert_eq!(xml(&saved, USER_PATH), USER_XML);
        assert!(xml(&saved, MASTER_PATH).contains("<signRequest>"));
        assert!(xml(&saved, "word/document.xml").contains(">sold<"));
        assert_eq!(
            reopen(&saved)["nativeContentControls"][0]["properties"]["metadata"]["nativeOformRole"]
                ["role"],
            "buyer"
        );
    }
}

#[test]
fn a_broken_recipient_link_retains_its_parts_without_granting_a_role() {
    let data = reopen(&export(&model(r#"<w:oform r:id="rId1"/>"#, "missing-id")));
    let role = &data["nativeContentControls"][0]["properties"]["metadata"]["nativeOformRole"];
    assert_eq!(role["unavailable"], true);
    assert!(role["role"].is_null());
    assert!(data["nativeOformSource"]["package"].is_object());
}

#[test]
fn native_sdk_untyped_recipient_relationship_uses_the_actual_user_master() {
    let input = export(&model(r#"<w:oform r:id="rId1"/>"#, "rId1"));
    let mut archive = ZipArchive::new(Cursor::new(&input)).expect("fixture is a DOCX archive");
    let mut edited = ZipWriter::new(Cursor::new(Vec::new()));
    let mut changed = false;
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).expect("fixture entry");
        let name = entry.name().expect("entry name").into_owned();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).expect("data is readable");
        if name == "oform/fieldMasters/_rels/fieldMaster1.xml.rels" {
            let original = String::from_utf8(data).expect("rels XML is UTF-8");
            let untyped = original.replace(&format!(r#" Type="{USER}""#), "");
            assert_ne!(original, untyped);
            data = untyped.into_bytes();
            changed = true;
        }
        edited
            .start_file(name, SimpleFileOptions::default())
            .expect("write fixture part");
        edited.write_all(&data).expect("copy fixture part");
    }
    assert!(changed);
    let source = edited
        .finish()
        .expect("edited archive is valid")
        .into_inner();
    let opened = reopen(&source);
    assert_eq!(
        opened["nativeContentControls"][0]["properties"]["metadata"]["nativeOformRole"]["role"],
        "buyer"
    );
    let mut save = model(r#"<w:oform r:id="rId1"/>"#, "rId1");
    save["contentControls"][0]["rawSdtPr"] =
        opened["nativeContentControls"][0]["properties"]["rawSdtPr"].clone();
    save["metadata"]["source"]["nativeOformSource"] = opened["nativeOformSource"].clone();
    let normalized = export(&save);
    assert_eq!(xml(&normalized, USER_PATH), USER_XML);
    assert_eq!(
        reopen(&normalized)["nativeContentControls"][0]["properties"]["metadata"]["nativeOformRole"]
            ["role"],
        "buyer"
    );
}
