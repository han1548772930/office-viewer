use office_parser::{DocumentModel, ParseErrorCode};

#[test]
fn native_parser_and_workbook_entry_return_the_same_typed_csv_model() {
    let bytes = b"Name,Score\nA,10\n";
    let parsed = office_parser::parse_office_bytes(bytes, "scores.csv")
        .expect("general parser accepts delimited workbook input");
    let workbook = office_parser::parse_excel_bytes(bytes, "scores.csv")
        .expect("spreadsheet parser accepts delimited workbook input");
    assert_eq!(parsed.format, "csv");
    assert!(
        matches!(&parsed.payload, DocumentModel::Spreadsheet(_)),
        "CSV must produce an editable spreadsheet model"
    );
    assert_eq!(
        serde_json::to_value(parsed.payload).expect("the general CSV payload is serializable"),
        serde_json::to_value(workbook.payload).expect("the workbook CSV payload is serializable")
    );

    let error = office_parser::parse_document_bytes(bytes, "scores.csv")
        .expect_err("the word-processing parser must reject a spreadsheet");
    assert!(
        matches!(error.error.code, ParseErrorCode::UnsupportedFormat),
        "wrong-format errors preserve their structured code"
    );
}
