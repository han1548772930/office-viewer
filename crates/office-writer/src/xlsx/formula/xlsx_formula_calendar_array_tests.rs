//! Calendar helpers must retain array ownership through native XLSX writing.
use super::*;

fn array_workbook(dynamic: bool, dates: bool) -> WorkbookInput {
    let formula = if dates { "={1462;1463;1464}" } else { "={10;20;30}" };
    let mut anchor = json!({"formula": formula, "value": if dates { 0 } else { 10 },
        "dataType": "formula", "cachedDataType": "number",
        "metadata": {"chartDependencyFormulaSource": {
            "version": 1, "formula": formula, "date1904": false, "dateResult": dates
        }, "nativeFormula": {"type": "array", "formula": formula, "fixed": {"rows": 3, "columns": 1}}}});
    if dynamic {
        anchor["metadata"]["nativeFormula"] = json!({"type": "array", "formula": formula, "dynamic": {"collapsed": false}});
        anchor["metadata"]["formulaSpill"] = json!({"version": 1, "rows": 3, "columns": 1});
    }
    let mut workbook: WorkbookInput = serde_json::from_value(json!({
        "kind": "workbook", "date1904": true, "activeSheetId": "data",
        "sheets": [{"id": "data", "name": "Data", "cells": {
            "1:1": anchor,
            "2:1": {"value": if dates { 1 } else { 20 }, "dataType": "number",
                "style": {"numberFormat": if dates { "yyyy-mm-dd" } else { "General" }}},
            "3:1": {"value": if dates { 2 } else { 30 }, "dataType": "number",
                "style": {"numberFormat": if dates { "yyyy-mm-dd" } else { "General" }}},
            "2:2": {"value": 9, "dataType": "number"}
        }}]
    })).expect("array fixture must deserialize");
    super::super::calculated_columns::prepare(&mut workbook, &mut Vec::new())
        .expect("array intent must normalize");
    workbook
}

#[test]
fn calendar_helpers_keep_fixed_and_dynamic_children_as_cached_values() {
    for dynamic in [false, true] {
        for dates in [false, true] {
            let mut workbook = array_workbook(dynamic, dates);
            prepare(&mut workbook, &mut Vec::new()).expect("valid array must project");
            let helper = &workbook.sheets[1];
            for (key, value) in [("2:1", if dates { 1463.0 } else { 20.0 }),
                ("3:1", if dates { 1464.0 } else { 30.0 })] {
                let child = &helper.cells[key];
                assert!(child.get("formula").is_none_or(Value::is_null),
                    "array child {key} must be owned by its anchor, got {child}");
                assert_eq!(child["value"].as_f64(), Some(value), "calendar cache must survive");
                assert_eq!(child["dataType"], "number", "child retains its scalar cache type");
            }
            assert_eq!(helper.cells["2:2"]["formula"], "='Data'!C3",
                "an adjacent scalar must remain a live reference");
            assert_eq!(helper.cells["1:1"]["metadata"]["nativeFormula"]["type"], "array",
                "the helper anchor must keep native array intent");
        }
    }
}

#[test]
fn authored_array_references_the_entire_calculation_result() {
    for dynamic in [false, true] {
        let mut workbook = array_workbook(dynamic, false);
        prepare(&mut workbook, &mut Vec::new()).expect("valid array must project");
        let expected = if dynamic { "=_xlfn.ANCHORARRAY('_ovcal1900_1'!B2)" }
            else { "='_ovcal1900_1'!B2:B4" };
        assert_eq!(workbook.sheets[0].cells["1:1"]["formula"], expected,
            "a single-cell reference cannot recalculate the complete array");
    }
}
