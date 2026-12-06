//! Implementation drafts: native parsing and real XLSX roundtrip, not executed.
use crate::parser;
use crate::xml_data;
use serde_json::{Value, json};

fn sheet(source: &str) -> Value {
    let parsed =
        parser::parse_office_bytes(source.as_bytes(), "data.xml").expect("XML fixture parses");
    serde_json::to_value(parsed).expect("DTO serializes")["payload"]["data"]["sheets"][0].clone()
}
fn value(sheet: &Value, row: u64, col: u64) -> Value {
    sheet["cells"]
        .as_array()
        .expect("cell list")
        .iter()
        .find(|cell| cell["row"] == row && cell["col"] == col)
        .map(|cell| cell["value"].clone())
        .unwrap_or(Value::Null)
}

#[test]
fn repeated_records_inherit_scalars_keep_holes_and_preserve_types() {
    let result = sheet(
        r#"<data region="East"><item><id>001</id><amount>12.5</amount><ok>true</ok></item><item><id>=1+1</id><ok>false</ok></item></data>"#,
    );
    assert_eq!(result["rowCount"], 3);
    assert_eq!(result["columnCount"], 4);
    assert_eq!(value(&result, 0, 0), "region");
    assert_eq!(value(&result, 0, 1), "id");
    assert_eq!(value(&result, 1, 0), "East");
    assert_eq!(value(&result, 2, 0), "East");
    assert_eq!(value(&result, 1, 1), "001");
    assert_eq!(value(&result, 1, 2), json!(12.5));
    assert_eq!(value(&result, 2, 2), Value::Null);
    assert_eq!(value(&result, 2, 3), false);
    assert_eq!(value(&result, 2, 1), "=1+1");
    assert!(
        result["cells"]
            .as_array()
            .expect("cells")
            .iter()
            .all(|cell| cell["formula"].is_null()),
        "imported XML text never becomes a formula"
    );
}

#[test]
fn nested_repetitions_inherit_parent_values_without_cartesian_products() {
    let result = sheet(
        r#"<r><order id="a"><line>1</line><line>2</line><tag>x</tag><tag>y</tag></order><order id="b"><line>3</line></order></r>"#,
    );
    assert_eq!(result["rowCount"], 6);
    assert_eq!(value(&result, 4, 0), "a");
    assert_eq!(value(&result, 5, 0), "b");
    assert_eq!(value(&result, 1, 1).as_f64(), Some(1.0));
    assert_eq!(value(&result, 2, 1).as_f64(), Some(2.0));
    assert_eq!(value(&result, 3, 2), "x");
    assert_eq!(value(&result, 4, 2), "y");
    assert_eq!(value(&result, 5, 1).as_f64(), Some(3.0));
}

#[test]
fn namespaces_mixed_text_and_empty_columns_remain_distinct() {
    let result = sheet(
        r#"<r xmlns:a="urn:a" xmlns:b="urn:b"><a:name>A&amp;B</a:name><b:name><![CDATA[C<D]]></b:name><text>before<x/>after</text></r>"#,
    );
    assert_eq!(result["columnCount"], 4);
    assert_eq!(value(&result, 0, 0), "a:name");
    assert_eq!(value(&result, 0, 1), "b:name");
    assert_eq!(value(&result, 1, 0), "A&B");
    assert_eq!(value(&result, 1, 1), "C<D");
    assert_eq!(value(&result, 1, 2), "beforeafter");
    assert_eq!(value(&result, 0, 3), "x");
}

#[test]
fn empty_container_occurrences_do_not_invent_columns_or_drop_records() {
    for source in [
        "<r><item/><item><name>A</name></item><item/></r>",
        "<r><item><name>A</name></item><item/><item/></r>",
    ] {
        let result = sheet(source);
        assert_eq!(result["columnCount"], 1);
        assert_eq!(result["rowCount"], 4);
        assert_eq!(value(&result, 0, 0), "name");
        assert_eq!(value(&result, 3, 0), Value::Null);
    }
    let result = sheet(r#"<r><item/><item id="A"/><item id="B"/></r>"#);
    assert_eq!(result["columnCount"], 1);
    assert_eq!(value(&result, 0, 0), "id");
    assert_eq!(value(&result, 1, 0), Value::Null);
    assert_eq!(value(&result, 2, 0), "A");
    let empty_leaf = sheet("<r><item><name/></item><item><name/></item></r>");
    assert_eq!(empty_leaf["columnCount"], 1);
    assert_eq!(value(&empty_leaf, 0, 0), "name");
}

#[test]
fn dates_currency_and_percent_are_typed_without_losing_ambiguous_text() {
    let result = sheet(
        "<r><date>1904-01-01T12:00:00</date><leap>1900-02-29</leap><money>$1,234.50</money><post>12.5 EUR</post><pct>25%</pct><invalid>2023-02-29</invalid><code>0012 USD</code><zone>2024-01-01T00:00:00Z</zone></r>",
    );
    assert_eq!(value(&result, 1, 0), json!(1462.5));
    assert_eq!(value(&result, 1, 1), json!(60.0));
    assert_eq!(value(&result, 1, 2), json!(1234.5));
    assert_eq!(value(&result, 1, 3), json!(12.5));
    assert_eq!(value(&result, 1, 4), json!(0.25));
    assert_eq!(value(&result, 1, 5), "2023-02-29");
    assert_eq!(value(&result, 1, 6), "0012 USD");
    assert_eq!(value(&result, 1, 7), "2024-01-01T00:00:00Z");
    let cells = result["cells"].as_array().expect("typed cell list");
    let date = cells
        .iter()
        .find(|cell| cell["row"] == 1 && cell["col"] == 0)
        .expect("date cell");
    assert_eq!(date["authoredStyle"]["numberFormat"], "yyyy-mm-dd hh:mm:ss");
    assert_eq!(date["metadata"]["xmlDataDate1900"], true);
    for invalid in ["$1,23.50", "$NaN", "$9007199254740992", "1,234, EUR"] {
        assert_eq!(
            value(&sheet(&format!("<r><v>{invalid}</v></r>")), 1, 0),
            invalid
        );
    }
}

#[test]
fn utf16_and_non_bmp_text_use_the_same_import_path() {
    for little in [true, false] {
        let mut bytes = if little {
            vec![0xff, 0xfe]
        } else {
            vec![0xfe, 0xff]
        };
        for unit in "<r><name>中😀</name></r>".encode_utf16() {
            bytes.extend(if little {
                unit.to_le_bytes()
            } else {
                unit.to_be_bytes()
            });
        }
        let result = parser::parse_excel_bytes(&bytes, "DATA.XML").expect("UTF-16 XML parses");
        let encoded = serde_json::to_value(result).expect("DTO serializes");
        assert_eq!(
            value(&encoded["payload"]["data"]["sheets"][0], 1, 0),
            "中😀"
        );
    }
}

#[test]
fn malformed_xml_and_both_task_budgets_reject_without_partial_results() {
    for source in [
        "<r><x></r>",
        "<r/><r/>",
        "<!DOCTYPE r [<!ENTITY x 'a'>]><r>&x;</r>",
        "<p:r/>",
    ] {
        assert!(
            parser::parse_office_bytes(source.as_bytes(), "invalid.xml").is_err(),
            "malformed XML must not publish: {source}"
        );
    }
    let source = b"<r><item>42</item><item>43</item></r>";
    assert!(
        xml_data::parse_with_budget(source, "budget.xml", 64, 1_000_000).is_err(),
        "structure budget is enforced before allocation"
    );
    assert!(
        xml_data::parse_with_budget(source, "budget.xml", 1_000_000, 64).is_err(),
        "output budget limits expanded cells"
    );
}

#[test]
fn imported_values_roundtrip_through_the_existing_xlsx_writer() {
    let imported = sheet("<r><item><text>=1+1</text><n>42</n><ok>true</ok></item></r>");
    let mut cells = serde_json::Map::new();
    for cell in imported["cells"].as_array().expect("cells") {
        cells.insert(format!("{}:{}", cell["row"], cell["col"]), cell.clone());
    }
    let snapshot = json!({"kind":"workbook","id":"xml","name":"XML","activeSheetId":"data",
        "sheets":[{"id":"data","name":"Data","cells":cells,"rowCount":2,"columnCount":3}]});
    let (bytes, _) = office_writer::export_xlsx_bytes(&snapshot.to_string())
        .expect("existing writer accepts imported values");
    let reopened =
        parser::parse_office_bytes(&bytes, "reopened.xlsx").expect("native XLSX reopens");
    let result = serde_json::to_value(reopened).expect("DTO serializes");
    let data = &result["payload"]["data"]["sheets"][0];
    assert_eq!(value(data, 1, 0), "=1+1");
    assert_eq!(value(data, 1, 1).as_f64(), Some(42.0));
    assert_eq!(value(data, 1, 2), true);
}

#[test]
fn native_xlsx_retains_exact_xml_source_without_overriding_edited_cells() {
    use std::io::{Cursor, Read};
    use zip::ZipArchive;

    let source =
        "<?xml version=\"1.0\"?><r xmlns:x=\"urn:test\"><x:item><![CDATA[A<B]]></x:item></r>";
    let snapshot = json!({"kind":"workbook","id":"xml","name":"XML","activeSheetId":"data",
        "sheets":[{"id":"data","name":"Data","cells":{"D3":{"row":2,"col":3,"value":"edited"}},
            "metadata":{"xmlDataImport":{"version":1,"source":source,
                "range":{"startRow":2,"endRow":3,"startCol":3,"endCol":3}}}}]});
    let (bytes, _) =
        office_writer::export_xlsx_bytes(&snapshot.to_string()).expect("XML source saves");
    let mut archive = ZipArchive::new(Cursor::new(&bytes)).expect("XLSX archive");
    let mut saved = String::new();
    archive
        .by_name("customXml/officeStudioXmlSource1.xml")
        .expect("real XML source part")
        .read_to_string(&mut saved)
        .expect("UTF-8 source");
    assert_eq!(saved, source);
    let parsed = parser::parse_office_bytes(&bytes, "reopened.xlsx").expect("source reopens");
    let result = serde_json::to_value(parsed).expect("DTO serializes");
    let data = &result["payload"]["data"]["sheets"][0];
    assert_eq!(value(data, 2, 3), "edited");
    assert_eq!(
        data["sourceAxisDimensions"]["xmlDataImport"]["source"],
        source
    );
    assert_eq!(
        data["sourceAxisDimensions"]["xmlDataImport"]["range"]["startCol"],
        3
    );
}
