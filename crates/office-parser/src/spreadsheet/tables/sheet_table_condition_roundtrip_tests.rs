//! Deferred IO contracts. Rule evaluation remains in the shared table predicate.
use super::{export, parsed, rewrite, rewrite_part, source, table_model};
use serde_json::{Value, json};

fn criterion(info: Value) -> Value { json!({ "kind": "tableCondition", "filterInfo": info }) }
fn authored(info: Value) -> Value {
    let mut sheet = source(); sheet["autoFilter"]["columns"]["1"] = criterion(info); sheet
}
fn replace_native(xml: String, predicate: &str) -> String {
    let start = xml.find("<autoFilter ").unwrap();
    let end = xml[start..].find("</autoFilter>").unwrap() + start + "</autoFilter>".len();
    format!("{}<autoFilter ref=\"B1:B10\"><filterColumn colId=\"0\">{predicate}</filterColumn></autoFilter>{}", &xml[..start], &xml[end..])
}

#[test]
fn authored_conditions_keep_nested_definitions_iso_operands_and_epoch_zero_anchors() {
    for info in [
        json!({ "conditionType": "string", "compareType": "notContains", "expectedValue": "A*?~" }),
        json!({ "conditionType": "number", "compareType": "notBetween", "expectedValue": [8.0, 2.0] }),
        json!({ "conditionType": "number", "compareType": "above" }),
        json!({ "conditionType": "number", "compareType": "topN", "expectedValue": 3.0 }),
        json!({ "conditionType": "date", "compareType": "between", "expectedValue": ["0001-01-01", "1900-02-29T12:00:00"] }),
        json!({ "conditionType": "date", "compareType": "today", "anchorTime": 0.0 }),
        json!({ "conditionType": "logic", "compareType": "or", "expectedValue": [
            { "conditionType": "date", "compareType": "yearToDate" },
            { "conditionType": "logic", "compareType": "and", "expectedValue": [
                { "conditionType": "string", "compareType": "startsWith", "expectedValue": "A" },
                { "conditionType": "number", "compareType": "above" }
            ] }
        ] }),
    ] {
        let reopened = parsed(&export(authored(info.clone())));
        let sheet = &reopened["payload"]["data"]["sheets"][0];
        assert_eq!(sheet["autoFilter"]["columns"]["1"], criterion(info));
        assert_eq!(sheet["hiddenRows"], json!([3]));
        assert_eq!(sheet["autoFilter"]["filteredRows"], json!([2, 3, 5]));
    }
}

#[test]
fn native_date_and_average_definitions_remain_dynamic_instead_of_using_cached_thresholds() {
    let native_types = ["today", "yesterday", "tomorrow", "thisWeek", "lastWeek", "nextWeek", "thisMonth", "lastMonth", "nextMonth",
        "thisQuarter", "lastQuarter", "nextQuarter", "thisYear", "lastYear", "nextYear", "yearToDate",
        "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12", "Q1", "Q2", "Q3", "Q4", "aboveAverage", "belowAverage"];
    let bytes = export(source());
    for native_type in native_types {
        let edited = rewrite(&bytes, |xml| replace_native(xml, &format!("<dynamicFilter type=\"{native_type}\" val=\"46000.5\" maxVal=\"46001\"/>")));
        let reopened = parsed(&edited);
        let expected = if native_type.ends_with("Average") {
            json!({ "conditionType": "number", "compareType": if native_type == "aboveAverage" { "above" } else { "below" } })
        } else { json!({ "conditionType": "date", "compareType": if native_type.starts_with('M') || native_type.starts_with('Q') { native_type.to_lowercase() } else { native_type.into() } }) };
        assert_eq!(reopened["payload"]["data"]["sheets"][0]["autoFilter"]["columns"]["1"], criterion(expected), "{native_type}");
    }
}

#[test]
fn native_rank_variants_import_the_definition_and_invalid_rules_stay_source() {
    let bytes = export(source());
    for (top, percent, compare) in [(1, 0, "topN"), (0, 0, "bottomN"),
        (1, 1, "topPercent"), (0, 1, "bottomPercent")] {
        let edited = rewrite(&bytes, |xml| replace_native(xml,
            &format!(r#"<top10 top="{top}" percent="{percent}" val="3" filterVal="2"/>"#)));
        assert_eq!(parsed(&edited)["payload"]["data"]["sheets"][0]["autoFilter"]["columns"]["1"],
            criterion(json!({ "conditionType": "number", "compareType": compare, "expectedValue": 3.0 })),
            "the native cached threshold must not replace the rank operand");
    }
    for predicate in [
        "<top10 val=\"0\"/>", "<top10 val=\"3.5\"/>", "<top10 val=\"NaN\"/>", "<top10 val=\"3\" filterVal=\"NaN\"/>",
        "<dynamicFilter type=\"today\" val=\"NaN\"/>", "<dynamicFilter type=\"M01\"/>",
    ] {
        let edited = rewrite(&bytes, |xml| replace_native(xml, predicate)); let reopened = parsed(&edited);
        let sheet = &reopened["payload"]["data"]["sheets"][0];
        assert!(sheet.get("autoFilter").is_none(), "{predicate}");
        assert_eq!(sheet["sourceAutoFilter"]["children"][0]["children"].as_array().unwrap().len(), 1);
        assert_eq!(sheet["hiddenRows"], json!([2, 3, 5]));
    }
}

#[test]
fn native_reapply_edit_invalidates_the_authored_dynamic_rule_without_freezing_import_to_a_cached_date() {
    let bytes = export(authored(json!({ "conditionType": "date", "compareType": "today" })));
    let edited = rewrite(&bytes, |xml| xml.replace("type=\"today\"", "type=\"tomorrow\""));
    let reopened = parsed(&edited); let sheet = &reopened["payload"]["data"]["sheets"][0];
    assert_eq!(sheet["autoFilter"]["columns"]["1"], criterion(json!({ "conditionType": "date", "compareType": "tomorrow" })));
    assert_eq!(sheet["sourceAxisDimensions"]["projectAutoFilterExtension"]["restored"], false);
}

#[test]
fn native_aggregation_uses_finite_public_number_values_and_excludes_the_table_total_row() {
    for (compare, expected) in [("above", 8.0 / 6.0), ("below", 8.0 / 6.0), ("topN", 2.0)] {
        let mut model = table_model(true);
        model["sheets"][0].as_object_mut().unwrap().remove("autoFilter");
        model["sheets"][0]["cells"]["5:1"] = json!({ "row": 5, "col": 1, "value": null, "metadata": { "error": null } });
        model["sheets"][0]["cells"]["6:1"] = json!({ "row": 6, "col": 1, "value": true });
        model["sheets"][0]["cells"]["7:1"] = json!({ "row": 7, "col": 1, "value": 1_000, "formula": "=NA()", "dataType": "number", "cachedDataType": "error" });
        model["sheets"][0]["cells"]["8:1"] = json!({ "row": 8, "col": 1, "value": null, "metadata": { "publicTableValueMissing": true } });
        model["sheets"][0]["cells"]["9:1"] = json!({ "row": 9, "col": 1, "value": 1_000_000 });
        model["tables"][0]["showTotalsRow"] = json!(true);
        model["tables"][0]["autoFilter"]["columns"]["1"] = criterion(if compare == "topN" {
            json!({ "conditionType": "number", "compareType": compare, "expectedValue": 2 })
        } else { json!({ "conditionType": "number", "compareType": compare }) });
        let (bytes, _) = office_writer::export_xlsx_bytes(&model.to_string()).unwrap();
        let reopened = parsed(&bytes);
        // Read through the preserved XML part, independently of the project rule.
        let mut native_xml = String::new();
        use std::io::{Cursor, Read};
        let mut archive = zip::ZipArchive::new(Cursor::new(&bytes)).unwrap();
        archive.by_name("xl/tables/table1.xml").unwrap().read_to_string(&mut native_xml).unwrap();
        let root = office_io_common::conditional_format_xml::parse(&native_xml).unwrap();
        let filter = root.child("autoFilter").unwrap(); assert_eq!(filter.attribute_ns("", "ref"), Some("B1:B9"));
        let predicate = &filter.child("filterColumn").unwrap().children[0];
        let attr = if compare == "topN" { "filterVal" } else { "val" };
        assert!((predicate.attribute_ns("", attr).unwrap().parse::<f64>().unwrap() - expected).abs() < 1e-12);
        assert_eq!(reopened["payload"]["data"]["tables"][0]["autoFilter"]["columns"]["1"]["filterInfo"]["compareType"], compare);
    }
}

#[test]
fn iso_date_native_projection_uses_workbook_calendar_while_retaining_absolute_operands() {
    for (date1904, expected) in [(false, "1462"), (true, "0")] {
        let info = json!({ "conditionType": "date", "compareType": "afterOrEqual", "expectedValue": "1904-01-01" });
        let model = json!({ "kind": "workbook", "date1904": date1904, "sheets": [authored(info.clone())] });
        let (bytes, _) = office_writer::export_xlsx_bytes(&model.to_string()).unwrap(); let reopened = parsed(&bytes);
        let sheet = &reopened["payload"]["data"]["sheets"][0];
        assert_eq!(sheet["autoFilter"]["columns"]["1"], criterion(info));
        let actual = sheet["sourceAutoFilter"]["children"][0]["children"][0]["children"][0]["attributes"]["val"].as_str().unwrap().parse::<f64>().unwrap();
        assert_eq!(actual, expected.parse::<f64>().unwrap());
    }
}

#[test]
fn complex_or_anchored_rules_report_native_member_snapshot_and_restore_the_full_tree_for_tables() {
    for info in [
        json!({ "conditionType": "date", "compareType": "today", "anchorTime": 0.0 }),
        json!({ "conditionType": "logic", "compareType": "and", "expectedValue": [
            { "conditionType": "number", "compareType": "greaterThan", "expectedValue": 1.0 },
            { "conditionType": "number", "compareType": "lessThan", "expectedValue": 9.0 },
            { "conditionType": "string", "compareType": "contains", "expectedValue": "1" }
        ] }),
    ] {
        let mut model = table_model(true); model["tables"][0]["autoFilter"]["columns"]["1"] = criterion(info.clone());
        let (bytes, warnings) = office_writer::export_xlsx_bytes(&model.to_string()).unwrap();
        assert!(warnings.iter().any(|warning| warning.code == "AUTOFILTER_TABLE_CONDITION_SNAPSHOT"));
        assert_eq!(parsed(&bytes)["payload"]["data"]["tables"][0]["autoFilter"]["columns"]["1"], criterion(info));
    }
}

#[test]
fn external_table_dynamic_edit_uses_current_office_definition_instead_of_saved_project_rule() {
    let mut model = table_model(true); model["tables"][0]["autoFilter"]["columns"]["1"] = criterion(json!({ "conditionType": "date", "compareType": "q2" }));
    let (bytes, _) = office_writer::export_xlsx_bytes(&model.to_string()).unwrap();
    let edited = rewrite_part(&bytes, "xl/tables/table1.xml", |xml| xml.replace("type=\"Q2\"", "type=\"M3\""));
    assert_eq!(parsed(&edited)["payload"]["data"]["tables"][0]["autoFilter"]["columns"]["1"], criterion(json!({ "conditionType": "date", "compareType": "m3" })));
}
