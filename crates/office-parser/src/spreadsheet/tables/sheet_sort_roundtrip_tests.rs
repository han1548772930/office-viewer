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

#[test]
fn spreadsheetml_query_sort_hint_and_local_pivot_survive_native_xlsx_reopen() {
    const NAME: &str = "spreadsheetml-query-pivot-2003.xml";
    const LEGACY: &str = include_str!("../../../tests/fixtures/spreadsheetml-query-pivot-2003.xml");
    let initial = serde_json::to_value(
        crate::parser::parse_office_bytes(LEGACY.as_bytes(), NAME).expect("legacy workbook"),
    )
    .expect("serialize legacy workbook");
    let book = &initial["payload"]["data"];
    let sheet = &book["sheets"][0];
    let queries = json!([
        {"name":"InventoryQuery","hasHeaders":true,"policy":"fixedOverwrite"},
        {"name":"ComplexQuery","hasHeaders":true,"policy":"cacheOnly"},
        {"name":"DisabledQuery","hasHeaders":true,"policy":"disabled"}
    ]);
    let hint = json!({"orientation":"topToBottom","caseSensitive":true,
        "keys":[{"label":"Category","direction":"ascending"}]});
    assert_eq!(sheet["legacyQueryTables"], queries);
    assert_eq!(sheet["legacySortHint"], hint);
    assert!(
        sheet["sortInfo"].is_null(),
        "a caption does not prescribe a native sort region"
    );
    assert_eq!(
        sheet["cells"][2]["value"], "B",
        "opening does not apply the hint"
    );
    assert_eq!(book["definedNames"][0]["refersTo"], "=Data!$A$1:$B$4");
    let mut pivot = book["pivotTables"][0].clone();
    assert_eq!(pivot["name"], "InventorySummary");
    assert_eq!(pivot["fields"][1]["aggregation"], "sum");
    pivot["source"]["subUnitId"] = json!("data");
    pivot["anchor"]["subUnitId"] = json!("report");
    let sheets = book["sheets"].as_array().expect("legacy sheets").iter().enumerate().map(|(index,sheet)| {
        let cells = sheet["cells"].as_array().expect("legacy cells").iter().map(|cell| {
            let row = cell["row"].as_u64().expect("row");
            let col = cell["col"].as_u64().expect("column");
            (format!("{row}:{col}"), json!({"value":cell["value"]}))
        }).collect::<serde_json::Map<String, Value>>();
        let mut result = json!({"id":if index == 0 {"data"} else {"report"}, "name":sheet["name"],"cells":cells});
        if index == 0 {
            result["legacyQueryTables"] = queries.clone();
            result["legacySortHint"] = hint.clone();
        }
        result
    }).collect::<Vec<_>>();
    let (bytes, _) = office_writer::export_xlsx_bytes(&json!({"kind":"workbook", "sheets":sheets,
        "pivotTables":[pivot], "metadata":{"spreadsheetMlSource":LEGACY,"definedNames":book["definedNames"]}}).to_string())
        .expect("write native pivot and legacy compatibility state");
    let xml = worksheet(&bytes);
    assert!(
        !xml.contains("<sortState "),
        "the hint does not become a false native sort"
    );
    assert!(
        !xml.contains("example.invalid"),
        "connection is not published in the worksheet"
    );
    let reopened = parsed(&bytes);
    let data = &reopened["payload"]["data"];
    assert_eq!(data["sheets"][0]["legacySortHint"], hint);
    assert_eq!(data["sheets"][0]["legacyQueryTables"], queries);
    assert_eq!(data["spreadsheetMlSource"], LEGACY);
    assert_eq!(
        data["definedNames"][0]["refersTo"]
            .as_str()
            .expect("query region")
            .trim_start_matches('='),
        "Data!$A$1:$B$4"
    );
    assert_eq!(data["pivotTables"][0]["source"]["sheetName"], "Data");
    assert_eq!(
        data["pivotTables"][0]["outputRange"],
        book["pivotTables"][0]["outputRange"]
    );
}

#[test]
fn worksheet_and_table_sort_use_native_differential_styles_and_restore_current_colors() {
    let fill = json!({"kind":"cellColor","color":"#ff0000"});
    let text = json!({"kind":"fontColor","color":"#004488"});
    let range = json!({"startRow":0,"startCol":0,"endRow":2,"endCol":1});
    let body = json!({"startRow":1,"startCol":0,"endRow":2,"endCol":1});
    let sort = json!({"range":body,"orientation":"topToBottom","caseSensitive":false,
        "criteria":[{"column":0,"direction":"ascending","by":fill},{"column":0,"direction":"descending"}]});
    let table_sort = json!({"criteria":[{"columnId":"a","direction":"descending","by":text},
        {"columnId":"a","direction":"ascending","by":{"kind":"fontColor","color":null}},{"columnId":"a","direction":"ascending"}]});
    let workbook = json!({"kind":"workbook","sheets":[
        {"id":"s","name":"Sorted","sortInfo":sort,"cells":{"0:0":{"value":"Item"},"0:1":{"value":"Units"},"1:0":{"value":"B"},"2:0":{"value":"A"}}},
        {"id":"t","name":"Tables","cells":{"0:0":{"value":"Item"},"0:1":{"value":"Units"},"1:0":{"value":"B"},"2:0":{"value":"A"}}}],
        "tables":[{"id":"items","sheetId":"t","name":"Items","range":range,"showHeaderRow":true,
            "columns":[{"id":"a","name":"Item"},{"id":"b","name":"Units"}],"sortInfo":table_sort}]
    });
    let (bytes, _) = office_writer::export_xlsx_bytes(&workbook.to_string())
        .expect("native color sorting must export");
    assert!(
        worksheet(&bytes).contains("sortBy=\"cellColor\" dxfId="),
        "native key must bind its differential format"
    );
    let reopened = parsed(&bytes);
    let data = &reopened["payload"]["data"];
    assert_eq!(
        data["sheets"][0]["sortInfo"]["criteria"][0]["by"]["kind"],
        "cellColor"
    );
    assert_eq!(
        data["sheets"][0]["sortInfo"]["criteria"][0]["by"]["color"]
            .as_str()
            .expect("fill color")
            .to_ascii_lowercase(),
        "#ff0000"
    );
    assert_eq!(
        data["tables"][0]["sortInfo"]["criteria"][0]["by"]["color"]
            .as_str()
            .expect("font color")
            .to_ascii_lowercase(),
        "#004488"
    );
    assert_eq!(
        data["tables"][0]["sortInfo"]["criteria"][1]["by"],
        json!({"kind":"fontColor","color":null}),
        "automatic font color must use the native auto color instead of an explicit black dxf"
    );
    assert_eq!(
        data["tables"][0]["sortInfo"]["criteria"]
            .as_array()
            .expect("table sort levels")
            .len(),
        3,
        "explicit font color, automatic font color and values are three independent keys"
    );
}
