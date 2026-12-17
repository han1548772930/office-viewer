//! Native writer/parser compatibility drafts; execution is deferred.

use serde_json::{Value, json};
use std::io::{Cursor, Read};
use zip::ZipArchive;

fn roundtrip(compatibility: Value) -> Value {
    let model = json!({ "kind": "document", "name": "compatibility", "metadata": {
        "documentCompatibility": compatibility
    }, "blocks": [{ "id": "p", "type": "paragraph", "runs": [{ "text": "legacy page" }],
        "style": { "spaceBefore": 24, "pageBreakBefore": true }, "metadata": {} }] });
    let bytes = office_writer::export_docx_bytes(&model.to_string())
        .expect("write native settings")
        .0;
    let mut package = ZipArchive::new(Cursor::new(&bytes)).expect("native package");
    let mut xml = String::new();
    package
        .by_name("word/settings.xml")
        .expect("related settings")
        .read_to_string(&mut xml)
        .expect("UTF-8 settings");
    let source = office_io_common::document_compatibility::from_settings(Some(&xml))
        .expect("written native settings");
    assert_eq!(
        source.mode,
        compatibility
            .get("mode")
            .and_then(Value::as_u64)
            .map(|value| value as u32)
    );
    let parsed =
        crate::parser::parse_office_bytes(&bytes, "compatibility.docx").expect("native reopen");
    serde_json::to_value(parsed).expect("parser DTO")["payload"]["data"]["documentCompatibility"]
        .clone()
}

#[test]
fn native_modes_survive_writer_defaults_and_parser_projection() {
    for mode in [12, 14, 15, 16] {
        let parsed = roundtrip(json!({ "version": 1, "mode": mode }));
        assert_eq!(parsed["mode"], mode);
    }
    let absent = roundtrip(json!({ "version": 1 }));
    assert!(
        absent.get("mode").is_none(),
        "explicit absence is not replaced by writer mode 12"
    );
}

#[test]
fn unrelated_compatibility_options_survive_native_save_and_reopen() {
    let xml = r#"<w:compat xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:e="urn:example"><w:doNotUseHTMLParagraphAutoSpacing/><e:flag e:value="preserve"/></w:compat>"#;
    let parsed = roundtrip(json!({ "version": 1, "mode": 14, "sourceXml": xml }));
    assert_eq!(parsed["mode"], 14);
    let source = parsed["sourceXml"].as_str().expect("retained subtree");
    assert!(
        source.contains("doNotUseHTMLParagraphAutoSpacing"),
        "reader/writer must retain unmodeled compatibility flags"
    );
    assert!(
        source.contains("preserve"),
        "unknown native extensions remain authored source"
    );
}

#[test]
fn native_hanging_tab_flag_survives_typed_writer_parser_and_old_snapshot_sources() {
    for enabled in [true, false] {
        let xml = r#"<w:compat xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:e="urn:example"><w:noTabHangInd e:owner="keep"><e:child/></w:noTabHangInd><w:useFELayout/><e:flag/></w:compat>"#;
        let parsed =
            roundtrip(json!({"version":1,"mode":14,"noTabHangInd":enabled,"sourceXml":xml}));
        assert_eq!(parsed["noTabHangInd"], enabled);
        let retained = parsed["sourceXml"]
            .as_str()
            .expect("native compatibility subtree");
        assert!(
            retained.contains("e:owner=\"keep\"") && retained.contains("e:child"),
            "native setting foreign content survives"
        );
        assert!(
            retained.contains("useFELayout") && retained.contains("e:flag"),
            "unrelated compatibility settings survive"
        );
        let parsed = roundtrip(json!({"version":1,"noTabHangInd":enabled}));
        assert_eq!(
            parsed["noTabHangInd"], enabled,
            "a typed setting does not require old XML"
        );
    }
    let old = roundtrip(
        json!({"version":1,"sourceXml":"<w:compat xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:noTabHangInd/></w:compat>"}),
    );
    assert_eq!(
        old["noTabHangInd"], true,
        "an older snapshot retains its native setting when the new field is omitted"
    );
    assert!(
        roundtrip(json!({"version":1}))
            .get("noTabHangInd")
            .is_none(),
        "absence is not rewritten as a new authored flag"
    );
}

#[test]
fn native_manual_break_spacing_survives_writer_and_parser() {
    for enabled in [true, false] {
        let parsed = roundtrip(json!({"version":1, "doNotExpandShiftReturn":enabled}));
        assert_eq!(parsed["doNotExpandShiftReturn"], enabled);
    }
    let absent = roundtrip(json!({"version":1}));
    assert!(
        absent.get("doNotExpandShiftReturn").is_none(),
        "a missing manual break policy must remain unset"
    );
}
