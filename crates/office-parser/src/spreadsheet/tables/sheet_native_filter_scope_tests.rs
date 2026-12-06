//! Duplicate sheet/table filter scopes retain the project DTO and one native owner.

use std::io::{Cursor, Read};

use serde_json::json;

#[test]
fn real_excel_save_reopens_the_editable_workbook_and_chart() {
    let bytes =
        include_bytes!("../../../../../tests/fixtures/exchange/native-excel-synthetic-roundtrip.xlsx");
    let parsed = crate::parser::parse_office_bytes(bytes, "native-excel.xlsx")
        .expect("actual Excel 16 save must parse without dropping drawing resources");
    let data = serde_json::to_value(parsed).expect("parser DTO");
    let sheet = &data["payload"]["data"]["sheets"][0];
    assert!(
        sheet["cells"]
            .as_array()
            .expect("cells")
            .iter()
            .any(|cell| cell["row"] == 1
                && cell["col"] == 0
                && cell["value"] == "生产表格回环验证"),
        "Excel-saved edit must survive the real parser"
    );
    assert_eq!(sheet["charts"].as_array().expect("charts").len(), 1);
}

#[test]
fn table_owned_native_scope_keeps_independent_sheet_filter_and_freeze_after_reopen() {
    let range = json!({"startRow":0,"startCol":0,"endRow":2,"endCol":1});
    let sheet_filter = json!({"range":range,"columns":{"0":{"kind":"values", "selectedItems":["A"]}},"filteredRows":[2]});
    let table_filter = json!({"range":range,"columns":{},"filteredRows":[]});
    let model = json!({"kind":"workbook","sheets":[{"id":"data","name":"Data",
        "frozenRows":1,"autoFilter":sheet_filter,"cells":{"0:0":{"value":"Item"},
        "0:1":{"value":"Qty"},"1:0":{"value":"A"},"1:1":{"value":5},
        "2:0":{"value":"B"},"2:1":{"value":8}}}],
        "tables":[{"id":"items","name":"Items","sheetId":"data","range":range,
        "columns":[{"id":"item","name":"Item"},{"id":"qty","name":"Qty"}],
        "autoFilter":table_filter}]});
    let (bytes, warnings) =
        office_writer::export_xlsx_bytes(&model.to_string()).expect("valid model");
    assert!(
        warnings
            .iter()
            .any(|warning| warning.code == "WORKSHEET_FILTER_USES_TABLE_SCOPE"),
        "distinct predicates need an explicit native projection diagnostic"
    );
    let mut archive = zip::ZipArchive::new(Cursor::new(&bytes)).expect("valid package");
    let mut xml = String::new();
    archive
        .by_name("xl/worksheets/sheet1.xml")
        .expect("worksheet")
        .read_to_string(&mut xml)
        .expect("worksheet text");
    assert!(
        !xml.contains("<autoFilter"),
        "Excel accepts one filter owner for the scope"
    );
    let parsed = crate::parser::parse_office_bytes(&bytes, "scope.xlsx").expect("parse export");
    let value = serde_json::to_value(parsed).expect("parser DTO");
    let sheet = &value["payload"]["data"]["sheets"][0];
    assert_eq!(
        sheet["autoFilter"], sheet_filter,
        "project sheet predicate must survive"
    );
    assert_eq!(
        sheet["freezePanes"]["rows"], 1,
        "freeze count must survive the valid pane projection"
    );
    assert_eq!(
        value["payload"]["data"]["tables"][0]["autoFilter"],
        table_filter
    );
}
