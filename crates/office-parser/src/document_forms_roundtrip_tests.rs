//! Deferred native form-property writer/parser contracts, including external edits.
use std::io::{Cursor, Read, Write};

use serde_json::{Value, json};
use zip::{ZipArchive, ZipWriter, write::SimpleFileOptions};

fn model() -> Value {
    json!({
        "kind": "document",
        "blocks": [{"id": "p", "type": "paragraph", "runs": [{"text": "12-34"}]}],
        "contentControls": [{
            "id": "form", "type": "text", "placement": "inline", "blockId": "p",
            "startOffset": 0, "endOffset": 5, "multiLine": false,
            "form": {"key": "number", "label": "Number", "helpText": "Enter a number", "required": true},
            "textForm": {"maxCharacters": 8, "format": {"type": "mask", "value": "99-99", "symbols": "0123456789-"}, "comb": {"widthTwips": 200}},
            "rawSdtPr": "<w:sdtPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x=\"urn:retained\"><w:formPr w:key=\"stale\" x:flag=\"keep\"><w:shd w:fill=\"FF0000\"/></w:formPr><w:textFormPr w:autoFit=\"1\"><w:comb w:width=\"200\"/><w:format w:type=\"none\" x:future=\"yes\"/></w:textFormPr></w:sdtPr>"
        }]
    })
}

fn export(value: &Value) -> Vec<u8> {
    office_writer::export_docx_bytes(&value.to_string())
        .expect("the native writer accepts the form fixture")
        .0
}

fn xml(bytes: &[u8]) -> String {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).expect("writer emits a ZIP");
    let mut result = String::new();
    archive
        .by_name("word/document.xml")
        .expect("document part exists")
        .read_to_string(&mut result)
        .expect("document XML is UTF-8");
    result
}

fn reopen(bytes: &[u8]) -> Value {
    let envelope = crate::parser::parse_office_bytes(bytes, "forms.docx")
        .expect("the real parser accepts the form package");
    serde_json::to_value(envelope).expect("the envelope serializes")["payload"]["data"]
        ["nativeContentControls"][0]["properties"].clone()
}

fn edit(bytes: &[u8], change: impl FnOnce(String) -> String) -> Vec<u8> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).expect("source ZIP is valid");
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let mut change = Some(change);
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).expect("ZIP entry exists");
        let name = entry.name().expect("ZIP entry has a name").into_owned();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).expect("ZIP entry is readable");
        if name == "word/document.xml" {
            data = change.take().expect("document part occurs once")(
                String::from_utf8(data).expect("document XML is UTF-8"),
            )
            .into_bytes();
        }
        writer
            .start_file(name, SimpleFileOptions::default())
            .expect("new entry opens");
        writer.write_all(&data).expect("new entry writes");
    }
    assert!(change.is_none(), "an actual native part must be edited");
    writer.finish().expect("ZIP completes").into_inner()
}

#[test]
fn native_form_properties_reopen_and_retain_unmodeled_extensions() {
    let source = model();
    let bytes = export(&source);
    let written = xml(&bytes);
    for retained in [
        "w:autoFit=\"1\"",
        "w:comb",
        "x:flag=\"keep\"",
        "x:future=\"yes\"",
        "w:shd",
    ] {
        assert!(
            written.contains(retained),
            "native extension must survive: {retained}"
        );
    }
    assert!(
        !written.contains("w:key=\"stale\""),
        "typed fields replace stale source attributes"
    );
    let properties = reopen(&bytes);
    assert_eq!(properties["form"], source["contentControls"][0]["form"]);
    assert_eq!(
        properties["textForm"],
        source["contentControls"][0]["textForm"]
    );
    assert_eq!(properties["multiLine"], false);
}

#[test]
fn external_native_form_edits_override_authored_source_metadata() {
    let bytes = edit(&export(&model()), |xml| {
        xml.replace("w:key=\"number\"", "w:key=\"external\"")
            .replace("w:required=\"1\"", "w:required=\"0\"")
            .replace("w:type=\"mask\"", "w:type=\"regExp\"")
            .replace("w:val=\"99-99\"", "w:val=\"[0-9]+\"")
    });
    let properties = reopen(&bytes);
    assert_eq!(properties["form"]["key"], "external");
    assert_eq!(properties["form"]["required"], false);
    assert_eq!(properties["textForm"]["format"]["type"], "regExp");
    assert_eq!(properties["textForm"]["format"]["value"], "[0-9]+");
}

#[test]
fn removing_typed_form_properties_removes_stale_native_form_fields() {
    let mut source = model();
    let control = source["contentControls"][0]
        .as_object_mut()
        .expect("control is an object");
    control.remove("form");
    control.remove("textForm");
    let written = xml(&export(&source));
    assert!(
        !written.contains("w:formPr"),
        "removed form metadata must not reappear"
    );
    assert!(
        !written.contains("w:textFormPr"),
        "removed text-form metadata must not reappear"
    );
}

#[test]
fn radio_group_and_checked_symbols_roundtrip_in_native_word_properties() {
    let mut source = model();
    source["contentControls"][0]["type"] = json!("checkbox");
    source["contentControls"][0]["checkbox"] = json!({"checked": true, "groupKey": "choices"});
    source["contentControls"][0]
        .as_object_mut()
        .expect("control is an object")
        .remove("textForm");
    let bytes = export(&source);
    let written = xml(&bytes);
    assert!(
        written.contains("<w14:groupKey w14:val=\"choices\""),
        "group is native XML"
    );
    let properties = reopen(&bytes);
    assert_eq!(properties["checkbox"]["groupKey"], "choices");
    assert_eq!(properties["checkbox"]["checked"], true);
    assert_eq!(properties["checkbox"]["checkedState"]["value"], "25CF");
    assert_eq!(properties["checkbox"]["uncheckedState"]["value"], "25CB");
}

#[test]
fn comb_width_placeholder_and_border_roundtrip_as_native_properties() {
    let mut source = model();
    source["contentControls"][0]["textForm"]["comb"] = json!({
        "widthTwips": -125, "widthRule": "atLeast", "placeholderSymbol": "·",
        "placeholderFont": "Aptos", "border": {"style": "double", "widthPt": 0.75, "color": "FF0000"}
    });
    let bytes = export(&source);
    let written = xml(&bytes);
    assert!(
        written.contains("w:combBorder"),
        "comb border must be native XML"
    );
    assert!(
        written.contains("w:width=\"-125\""),
        "relative width must retain its sign"
    );
    let properties = reopen(&bytes);
    assert_eq!(
        properties["textForm"]["comb"],
        source["contentControls"][0]["textForm"]["comb"]
    );
    let edited = edit(&bytes, |xml| {
        xml.replace("w:width=\"-125\"", "w:width=\"480\"")
            .replace("w:wRule=\"atLeast\"", "w:wRule=\"exact\"")
    });
    let external = reopen(&edited);
    assert_eq!(external["textForm"]["comb"]["widthTwips"], 480);
    assert_eq!(external["textForm"]["comb"]["widthRule"], "exact");
}

#[test]
fn office_signature_picture_survives_native_save_and_external_removal_wins() {
    let mut source = json!({
        "kind": "document",
        "blocks": [
            {"id": "anchor", "type": "paragraph", "runs": [{"text": ""}]},
            {"id": "artwork", "type": "image", "runs": [], "metadata": {"image": {
                "src": "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aXuoAAAAASUVORK5CYII=",
                "width": 24, "height": 12, "alt": "Imported artwork"
            }}}
        ],
        "contentControls": [{
            "id": "sign", "type": "picture", "placement": "block", "blockId": "anchor",
            "startOffset": 0, "endOffset": 0, "form": {"key": "sign", "required": true},
            "blockRange": {"blockIds": ["anchor", "artwork"]},
            "metadata": {"pictureBlockId": "artwork", "nativeSignatureForm": true}
        }]
    });
    let ordinary = export(&source);
    assert_eq!(
        reopen(&ordinary)["metadata"]["nativeSignatureForm"],
        Value::Null,
        "a studio cache cannot turn a native ordinary picture into a signature field"
    );
    let imported = edit(&ordinary, |xml| {
        xml.replace(
            "<w:picture/>",
            "<w:picture w:signature=\"1\" w:scaleFlag=\"2\"/>",
        )
    });
    let native = reopen(&imported);
    assert_eq!(native["metadata"]["nativeSignatureForm"], true);
    assert_eq!(native["form"]["required"], true);
    source["contentControls"][0]["rawSdtPr"] = native["rawSdtPr"].clone();
    source["contentControls"][0]["alias"] = json!("Edited after reopening");
    let saved = export(&source);
    let written = xml(&saved);
    assert!(
        written.contains("w:scaleFlag=\"2\""),
        "native picture layout survives"
    );
    assert!(
        written.contains("w:signature=\"1\""),
        "signature survives native writing"
    );
    let after_save = reopen(&saved);
    assert_eq!(after_save["metadata"]["nativeSignatureForm"], true);
    assert_eq!(after_save["alias"], "Edited after reopening");
    let cleared = edit(&saved, |xml| {
        xml.replace("w:signature=\"1\"", "w:signature=\"0\"")
    });
    assert_eq!(
        reopen(&cleared)["metadata"]["nativeSignatureForm"],
        Value::Null
    );
}
