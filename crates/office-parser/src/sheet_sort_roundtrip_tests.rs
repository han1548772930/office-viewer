//! Worksheet sorts are metadata about an applied order, not an import action.

use std::io::{Cursor, Read};

use serde_json::{Value, json};

use super::{export, parsed, rewrite};

fn worksheet(bytes: &[u8]) -> String {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).expect("XLSX package");
    let mut text = String::new();
    archive
        .by_name("xl/worksheets/sheet1.xml")
        .expect("worksheet part")
        .read_to_string(&mut text)
        .expect("worksheet text");
    text
}

#[test]
fn horizontal_keys_and_case_sensitivity_roundtrip_without_reordering_cells() {
    let sort = json!({"range":{"startRow":0,"startCol":1,"endRow":2,"endCol":3},
        "orientation":"leftToRight","caseSensitive":true,
        "criteria":[{"column":2,"direction":"descending"},{"column":0,"direction":"ascending"}]});
    let bytes = export(json!({"id":"s","name":"Sheet1","sortInfo":sort,
        "cells":{"2:1":{"value":"a"},"2:2":{"value":"z"}}}));
    let xml = worksheet(&bytes);
    assert!(xml.contains("<sortState ref=\"B1:D3\" columnSort=\"1\" caseSensitive=\"1\"><sortCondition ref=\"B3:D3\" descending=\"1\"/>"),
        "a horizontal sort identifies its key by a row reference");
    let document = parsed(&bytes);
    let sheet = &document["payload"]["data"]["sheets"][0];
    assert_eq!(sheet["sortInfo"], sort);
    assert!(
        sheet["cells"]
            .as_array()
            .expect("cell records")
            .iter()
            .any(|cell| cell["col"] == 1 && cell["row"] == 2 && cell["value"] == "a"),
        "the file's cached order must not change on open"
    );
}

#[test]
fn worksheet_autofilter_owns_the_matching_vertical_sort_once() {
    let sort = json!({"range":{"startRow":1,"startCol":0,"endRow":3,"endCol":1},
        "orientation":"topToBottom","caseSensitive":false,
        "criteria":[{"column":1,"direction":"ascending"}]});
    let bytes = export(json!({"id":"s","name":"Sheet1","sortInfo":sort,
        "autoFilter":{"range":{"startRow":0,"startCol":0,"endRow":3,"endCol":1},"columns":{},"filteredRows":[]},
        "cells":{"0:0":{"value":"Item"},"0:1":{"value":"Quantity"},"3:1":{"value":1}}}));
    let xml = worksheet(&bytes);
    assert_eq!(xml.matches("<sortState ").count(), 1);
    assert!(
        xml.contains("<autoFilter ref=\"A1:B4\"><sortState ref=\"A2:B4\""),
        "the matching data rows are sorted within their AutoFilter owner"
    );
    let reopened = parsed(&bytes);
    assert_eq!(reopened["payload"]["data"]["sheets"][0]["sortInfo"], sort);
    let native_other = rewrite(&bytes, |xml| {
        xml.replace(
            "ref=\"B2:B4\" descending=\"0\"",
            "ref=\"B2:B4\" sortBy=\"icon\" iconSet=\"3Arrows\" iconId=\"1\"",
        )
    });
    let reopened = parsed(&native_other);
    let sheet = &reopened["payload"]["data"]["sheets"][0];
    assert_eq!(sheet["sortInfo"], Value::Null);
    assert_eq!(
        sheet["sourceAxisDimensions"]["sourceSortState"]["children"][0]["attributes"]["sortBy"],
        "icon"
    );
}
