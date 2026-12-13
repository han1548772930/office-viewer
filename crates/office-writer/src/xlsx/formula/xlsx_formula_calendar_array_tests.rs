//! Calendar helpers must retain array ownership through native XLSX writing.
use super::*;
use office_io_common::conditional_format_xml;
use std::io::{Cursor, Read};

fn array_snapshot(dynamic: bool, dates: bool) -> Value {
    let formula = if dates {
        "={1462;1463;1464}"
    } else {
        "={10;20;30}"
    };
    let mut anchor = json!({"formula": formula, "value": if dates { 0 } else { 10 },
        "dataType": "formula", "cachedDataType": "number",
        "metadata": {"chartDependencyFormulaSource": {
            "version": 1, "formula": formula, "date1904": false, "dateResult": dates
        }, "nativeFormula": {"type": "array", "formula": formula, "fixed": {"rows": 3, "columns": 1}}}});
    if dynamic {
        anchor["metadata"]["nativeFormula"] =
            json!({"type": "array", "formula": formula, "dynamic": {"collapsed": false}});
        anchor["metadata"]["formulaSpill"] = json!({"version": 1, "rows": 3, "columns": 1});
    }
    json!({
        "kind": "workbook", "date1904": true, "activeSheetId": "data",
        "sheets": [{"id": "data", "name": "Data", "cells": {
            "1:1": anchor,
            "2:1": {"value": if dates { 1 } else { 20 }, "dataType": "number",
                "style": {"numberFormat": if dates { "yyyy-mm-dd" } else { "General" }}},
            "3:1": {"value": if dates { 2 } else { 30 }, "dataType": "number",
                "style": {"numberFormat": if dates { "yyyy-mm-dd" } else { "General" }}},
            "2:2": {"value": 9, "dataType": "number"}
        }}]
    })
}

fn array_workbook(dynamic: bool, dates: bool) -> WorkbookInput {
    let mut workbook: WorkbookInput = serde_json::from_value(array_snapshot(dynamic, dates))
        .expect("array fixture must deserialize");
    super::super::calculated_columns::prepare(&mut workbook, &mut Vec::new())
        .expect("array intent must normalize");
    workbook
}

#[test]
fn exported_xlsx_keeps_one_array_anchor_and_two_child_caches_per_sheet() {
    for dynamic in [false, true] {
        let snapshot = array_snapshot(dynamic, false);
        let (bytes, _) = crate::export_xlsx_bytes(&snapshot.to_string())
            .expect("calendar workbook must write a native XLSX package");
        let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).expect("valid XLSX archive");
        for name in ["xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"] {
            let mut xml = String::new();
            archive
                .by_name(name)
                .expect("worksheet part must exist")
                .read_to_string(&mut xml)
                .expect("worksheet XML must be readable");
            let part = conditional_format_xml::parse(&xml).expect("worksheet XML must parse");
            let rows = &part
                .child("sheetData")
                .expect("worksheet data must exist")
                .children;
            let cell = |address| {
                rows.iter()
                    .flat_map(|row| &row.children)
                    .find(|cell| cell.attribute_ns("", "r") == Some(address))
                    .expect("array cell must be present")
            };
            let formula = cell("B2").child("f").expect("anchor must have a formula");
            assert_eq!(
                formula.attribute_ns("", "t"),
                Some("array"),
                "{name} array type"
            );
            assert_eq!(
                formula.attribute_ns("", "ref"),
                Some("B2:B4"),
                "{name} result range"
            );
            for (address, expected) in [("B3", 20.0), ("B4", 30.0)] {
                let child = cell(address);
                assert!(
                    child.child("f").is_none(),
                    "{name}!{address} must have no formula"
                );
                let number = child
                    .child("v")
                    .and_then(|value| value.text.parse::<f64>().ok());
                assert_eq!(
                    number,
                    Some(expected),
                    "{name}!{address} must keep its cache"
                );
            }
        }
    }
}

#[test]
fn calendar_helpers_keep_fixed_and_dynamic_children_as_cached_values() {
    for dynamic in [false, true] {
        for dates in [false, true] {
            let mut workbook = array_workbook(dynamic, dates);
            prepare(&mut workbook, &mut Vec::new()).expect("valid array must project");
            let helper = &workbook.sheets[1];
            for (key, value) in [
                ("2:1", if dates { 1463.0 } else { 20.0 }),
                ("3:1", if dates { 1464.0 } else { 30.0 }),
            ] {
                let child = &helper.cells[key];
                assert!(
                    child.get("formula").is_none_or(Value::is_null),
                    "array child {key} must be owned by its anchor, got {child}"
                );
                assert_eq!(
                    child["value"].as_f64(),
                    Some(value),
                    "calendar cache must survive"
                );
                assert_eq!(
                    child["dataType"], "number",
                    "child retains its scalar cache type"
                );
            }
            assert_eq!(
                helper.cells["2:2"]["formula"], "='Data'!C3",
                "an adjacent scalar must remain a live reference"
            );
            assert_eq!(
                helper.cells["1:1"]["metadata"]["nativeFormula"]["type"], "array",
                "the helper anchor must keep native array intent"
            );
        }
    }
}

#[test]
fn authored_array_references_the_entire_calculation_result() {
    for dynamic in [false, true] {
        let mut workbook = array_workbook(dynamic, false);
        prepare(&mut workbook, &mut Vec::new()).expect("valid array must project");
        let expected = if dynamic {
            "=_xlfn.ANCHORARRAY('_ovcal1900_1'!B2)"
        } else {
            "='_ovcal1900_1'!B2:B4"
        };
        assert_eq!(
            workbook.sheets[0].cells["1:1"]["formula"], expected,
            "a single-cell reference cannot recalculate the complete array"
        );
    }
}


#[test]
fn retained_calendar_spill_source_and_helper_have_separate_spellings() {
    let mut workbook = array_workbook(true, false);
    let original = "=SUM(B2#)+N(\"B2#\")";
    workbook.sheets[0].cells.insert("1:4".into(), json!({
        "row": 1, "col": 4, "formula": original, "value": 60, "cachedDataType": "number",
        "metadata": {"chartDependencyFormulaSource": {
            "version": 1, "formula": original, "date1904": false, "dateResult": false
        }}
    }));
    let source = prepare(&mut workbook, &mut Vec::new()).unwrap().unwrap();
    let consumer = source.sheets[0].cells.iter().find(|cell| cell.row == 1 && cell.col == 4).unwrap();
    assert_eq!(consumer.formula_source.as_ref().unwrap()["formula"], original);
    let emitted = "=SUM(_xlfn.ANCHORARRAY('_ovcal1900_1'!B2))+N(\"B2#\")";
    assert_eq!(consumer.calculation_formula.as_deref(), Some(emitted));
    assert_eq!(workbook.sheets[1].cells["1:4"]["formula"], emitted);
    assert_eq!(workbook.sheets[1].cells["1:4"]["value"].as_f64(), Some(60.0));
}
