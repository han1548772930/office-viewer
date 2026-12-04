//! Deferred binary contracts for native locked/hidden cell style semantics.
use std::io::{Cursor, Read};

use serde_json::{Value, json};

#[test]
fn native_cell_protection_survives_real_xlsx_export_and_parse() {
    let snapshot = json!({"kind":"workbook","sheets":[{"id":"data","name":"Data","cells":{
        "0:0":{"row":0,"col":0,"value":3,"formula":"=1+2","style":{"protection":{"locked":false,"hidden":true}}},
        "0:1":{"row":0,"col":1,"value":7,"style":{"horizontal":"center","protection":{"locked":true,"hidden":false}}}
    }}]});
    let (bytes, _) = office_writer::export_xlsx_bytes(&snapshot.to_string()).expect("valid XLSX");
    let mut archive = zip::ZipArchive::new(Cursor::new(&bytes)).expect("ZIP package");
    let mut styles = String::new();
    archive
        .by_name("xl/styles.xml")
        .expect("styles part")
        .read_to_string(&mut styles)
        .expect("UTF-8 styles");
    assert!(
        styles.contains("applyProtection=\"1\""),
        "protection must be explicitly applied to the XF"
    );
    assert!(
        styles.contains("<protection locked=\"0\" hidden=\"1\"/>"),
        "unlocked hidden formula must retain its flags"
    );
    let parsed = crate::parser::parse_office_bytes(&bytes, "protection.xlsx").expect("parse XLSX");
    let value = serde_json::to_value(parsed).expect("parser DTO");
    let cells = value["payload"]["data"]["sheets"][0]["cells"]
        .as_array()
        .expect("cells");
    let first = cells
        .iter()
        .find(|cell| cell["row"] == 0 && cell["col"] == 0)
        .expect("formula cell");
    assert_eq!(
        first["style"]["protection"],
        json!({"locked":false,"hidden":true})
    );
    let second = cells
        .iter()
        .find(|cell| cell["row"] == 0 && cell["col"] == 1)
        .expect("second cell");
    assert_eq!(
        second["style"]["protection"],
        json!({"locked":true,"hidden":false})
    );
    assert_eq!(second["value"], Value::from(7));
}

#[test]
fn invalid_cell_protection_cannot_be_silently_ignored_by_export() {
    for protection in [
        json!({"locked":0}),
        json!({"hidden":"true"}),
        json!({"other":true}),
    ] {
        let snapshot = json!({"kind":"workbook","sheets":[{"id":"s","name":"Data","cells":{
            "0:0":{"row":0,"col":0,"value":1,"style":{"protection":protection}}
        }}]});
        assert!(
            office_writer::export_xlsx_bytes(&snapshot.to_string()).is_err(),
            "invalid protection is rejected at the typed boundary"
        );
    }
}
