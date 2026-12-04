//! Deferred real OPC worksheet protection round-trip contracts.
use serde_json::json;

#[test]
fn sheet_flags_credentials_and_vendor_attributes_survive_xlsx() {
    let protection = json!({"version":1,"flags":{"sheet":true,"objects":true,"formatRows":false,"selectLockedCells":true},
        "algorithmName":"SHA-512","saltValue":"AQIDBA==","hashValue":"BQYHCA==","spinCount":300,
        "legacyPasswordHash":"ABCD", "sourceXml":"<sheetProtection xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:v=\"urn:vendor\" v:keep=\"yes\" sheet=\"1\" password=\"FFFF\"/>"});
    let input = json!({"kind":"workbook","sheets":[{"id":"protected","name":"Data","nativeProtection":protection,"cells":{}}]});
    let (bytes, _) =
        office_writer::export_xlsx_bytes(&input.to_string()).expect("export native protection");
    let parsed = crate::parser::parse_office_bytes(&bytes, "protected.xlsx")
        .expect("parse native protection");
    let result = serde_json::to_value(parsed).expect("DTO");
    let saved = &result["payload"]["data"]["sheets"][0]["nativeProtection"];
    for key in [
        "flags",
        "algorithmName",
        "saltValue",
        "hashValue",
        "spinCount",
        "legacyPasswordHash",
    ] {
        assert_eq!(
            saved[key], protection[key],
            "native credential field {key} must survive"
        );
    }
    assert!(
        saved["sourceXml"]
            .as_str()
            .expect("source")
            .contains("v:keep=\"yes\""),
        "vendor attributes survive"
    );
    assert!(
        !saved["sourceXml"]
            .as_str()
            .expect("source")
            .contains("FFFF"),
        "typed hash replaces stale source hash"
    );
}

#[test]
fn invalid_native_flags_cannot_be_silently_dropped_by_writer() {
    for protection in [
        json!({"version":1,"flags":{"sheet":"true"}}),
        json!({"version":1,"flags":{"unknown":true}}),
        json!({"version":1,"flags":{},"legacyPasswordHash":"not a hash"}),
    ] {
        let input = json!({"kind":"workbook","sheets":[{"id":"s","name":"Data","nativeProtection":protection,"cells":{}}]});
        assert!(
            office_writer::export_xlsx_bytes(&input.to_string()).is_err(),
            "invalid native protection is rejected"
        );
    }
}
