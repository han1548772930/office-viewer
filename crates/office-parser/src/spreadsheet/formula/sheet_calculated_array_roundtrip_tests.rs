use super::{parsed, rewrite};
use serde_json::{Value, json};

fn model() -> Value {
    json!({ "kind": "workbook", "sheets": [{ "id": "data", "name": "Data", "cells": {
        "0:0": { "row": 0, "col": 0, "value": "X" }, "0:1": { "row": 0, "col": 1, "value": "Y" },
        "1:0": { "row": 1, "col": 0, "value": 10 },
        "1:1": { "row": 1, "col": 1, "value": 20, "formula": "=SUM(A2:A2)*2", "cachedDataType": "number",
            "metadata": { "nativeFormula": { "type": "array", "formula": "=SUM(A2:A2)*2", "attributes": { "aca": "1" } },
                "tableCalculatedColumn": { "tableId": "orders", "columnId": "y", "formulaIsArray": true, "formula": "=SUM(A2:A2)*2" } } }
    } }], "tables": [{ "id": "orders", "name": "Orders", "sheetId": "data", "range": { "startRow": 0, "endRow": 1, "startCol": 0, "endCol": 1 },
        "showHeaderRow": true, "showTotalsRow": false, "columns": [{ "id": "x", "name": "X" }, { "id": "y", "name": "Y", "formula": "=SUM(A2:A2)*2", "formulaIsArray": true }] }] })
}
fn encode(value: &Value) -> Vec<u8> {
    office_writer::export_xlsx_bytes(&value.to_string())
        .unwrap()
        .0
}
fn cell(reopened: &Value) -> &Value {
    reopened["payload"]["data"]["sheets"][0]["cells"]
        .as_array()
        .unwrap()
        .iter()
        .find(|cell| cell["row"] == 1 && cell["col"] == 1)
        .unwrap()
}

#[test]
fn per_cell_array_intent_writes_a_real_cse_anchor_and_reopens_current_formula_attributes() {
    let reopened = parsed(&encode(&model()));
    let source = &cell(&reopened)["nativeFormula"];
    assert_eq!(source["type"], "array");
    assert_eq!(source["reference"], "B2");
    assert_eq!(source["formula"], "=SUM(A2:A2)*2");
    assert_eq!(source["attributes"]["aca"], "1");
    assert_eq!(
        reopened["payload"]["data"]["tables"][0]["columns"][1]["formulaIsArray"],
        true
    );
}

#[test]
fn stopping_future_calculated_fill_keeps_existing_native_cse_cells() {
    let mut value = model();
    value["tables"][0]["columns"][1]["formula"] = json!("");
    value["tables"][0]["columns"][1]
        .as_object_mut()
        .unwrap()
        .remove("formulaIsArray");
    assert_eq!(
        cell(&parsed(&encode(&value)))["nativeFormula"]["reference"],
        "B2"
    );
}

#[test]
fn a_generated_table_marker_requires_the_real_data_column_and_matching_formula_without_reviving_stale_intent()
 {
    let mut value = model();
    value["sheets"][0]["cells"]["1:1"]["metadata"]
        .as_object_mut()
        .unwrap()
        .remove("nativeFormula");
    assert_eq!(
        cell(&parsed(&encode(&value)))["nativeFormula"]["type"],
        "array"
    );
    for marker in [
        json!({ "tableId": "orders", "columnId": "missing", "formulaIsArray": true, "formula": "=SUM(A2:A2)*2" }),
        json!({ "tableId": "orders", "columnId": "y", "formulaIsArray": true, "formula": "=Old()" }),
    ] {
        value["sheets"][0]["cells"]["1:1"]["metadata"]["tableCalculatedColumn"] = marker;
        let reopened = parsed(&encode(&value));
        assert!(cell(&reopened).get("nativeFormula").is_none());
        assert_eq!(
            cell(&reopened)["formula"]
                .as_str()
                .unwrap()
                .trim_start_matches('='),
            "SUM(A2:A2)*2"
        );
    }
}

#[test]
fn external_array_text_or_type_edits_take_precedence_over_old_table_definitions() {
    let bytes = encode(&model());
    let text = rewrite(&bytes, |xml| {
        xml.replace("SUM(A2:A2)*2</f>", "SUM(A2:A2)*3</f>")
    });
    assert_eq!(
        cell(&parsed(&text))["nativeFormula"]["formula"],
        "=SUM(A2:A2)*3"
    );
    let ordinary = rewrite(&bytes, |xml| xml.replace(" t=\"array\" ref=\"B2\"", ""));
    assert!(cell(&parsed(&ordinary)).get("nativeFormula").is_none());
}

#[test]
fn a_real_multi_cell_array_range_is_retained_as_source_and_lossy_export_is_rejected() {
    let bytes = rewrite(&encode(&model()), |xml| {
        xml.replace("ref=\"B2\"", "ref=\"B2:C3\"")
    });
    assert_eq!(cell(&parsed(&bytes))["nativeFormula"]["reference"], "B2:C3");
    let mut value = model();
    value["sheets"][0]["cells"]["1:1"]["metadata"]["unresolvedNativeFormula"] =
        json!({ "type": "array", "formula": "=SUM(A2:A2)*2", "reference": "B2:C3" });
    assert!(office_writer::export_xlsx_bytes(&value.to_string()).is_err());
}

#[test]
fn fixed_array_roundtrip_keeps_one_anchor_and_the_child_cache() {
    let legacy = r#"<?xml version="1.0"?>
      <Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
        <Worksheet ss:Name="Data"><Table>
          <Row ss:Index="2"><Cell ss:Index="2" ss:Formula="={1,2;3,4}" ss:ArrayRange="RC:R[1]C[1]"><Data ss:Type="Number">1</Data></Cell>
            <Cell><Data ss:Type="Number">2</Data></Cell></Row>
          <Row><Cell ss:Index="2"><Data ss:Type="Number">3</Data></Cell><Cell><Data ss:Type="Number">4</Data></Cell></Row>
        </Table></Worksheet>
      </Workbook>"#;
    let loaded = crate::parser::parse_office_bytes(legacy.as_bytes(), "legacy-array.xml")
        .expect("legacy fixed array workbook opens");
    let loaded = serde_json::to_value(loaded).expect("serialize workbook DTO");
    let imported = cell(&loaded);
    assert_eq!(imported["nativeFormula"]["reference"], "B2:C3");
    assert_eq!(imported["nativeFormula"]["formula"], "={1,2;3,4}");
    let value = json!({ "kind": "workbook", "sheets": [{ "id": "data", "name": "Data", "cells": {
        "1:1": { "row": 1, "col": 1, "formula": imported["formula"], "value": 1, "cachedDataType": "number",
            "metadata": { "nativeFormula": { "type": "array", "formula": imported["formula"], "fixed": { "rows": 2, "columns": 2 } } } },
        "1:2": { "row": 1, "col": 2, "value": 2 }, "2:1": { "row": 2, "col": 1, "value": 3 },
        "2:2": { "row": 2, "col": 2, "value": 4 }
    } }] });
    let bytes = encode(&value);
    let reopened = parsed(&bytes);
    assert_eq!(cell(&reopened)["nativeFormula"]["reference"], "B2:C3");
    assert_eq!(cell(&reopened)["nativeFormula"]["formula"], "={1,2;3,4}");
    let reopened_cells = reopened["payload"]["data"]["sheets"][0]["cells"]
        .as_array()
        .expect("reopened sparse cells");
    let child = reopened_cells
        .iter()
        .find(|cell| cell["row"] == 2 && cell["col"] == 2)
        .expect("native child retains its cached output");
    assert_eq!(child["value"].as_f64(), Some(4.0));
    assert!(child["formula"].is_null());
    assert_eq!(child["dataType"], "number");
    assert!(child["cachedDataType"].is_null());
    let dynamic_candidate = rewrite(&bytes, |xml| xml.replace("r=\"B2\"", "r=\"B2\" cm=\"1\""));
    assert_eq!(
        cell(&parsed(&dynamic_candidate))["nativeFormula"]["cellMetadataIndex"],
        1
    );
}

#[test]
fn implicit_array_cells_keep_typed_caches_and_empty_shared_followers_keep_formulas() {
    let mut value = model();
    value["tables"] = json!([]);
    let bytes = rewrite(&encode(&value), |xml| {
        let start = xml.find("<sheetData>").expect("worksheet sheetData");
        let end = xml.find("</sheetData>").expect("worksheet sheetData end") + "</sheetData>".len();
        let mut xml = xml;
        xml.replace_range(
            start..end,
            concat!(
                r#"<sheetData><row r="2"><c r="A2"><v>5</v></c>"#,
                r#"<c><f t="array" ref="B2:B3">{1;2}</f><v>1</v></c>"#,
                r#"<c><f t="shared" ref="C2:C3" si="0">A2*3</f><v>15</v></c></row>"#,
                r#"<row><c><v>6</v></c><c t="e"><v>#N/A</v></c>"#,
                r#"<c><f t="shared" si="0"/><v>18</v></c></row></sheetData>"#,
            ),
        );
        xml
    });
    let reopened = parsed(&bytes);
    assert_eq!(cell(&reopened)["nativeFormula"]["reference"], "B2:B3");
    let cells = reopened["payload"]["data"]["sheets"][0]["cells"]
        .as_array()
        .expect("reopened sparse cells");
    let at = |row, col| {
        cells
            .iter()
            .find(|cell| cell["row"] == row && cell["col"] == col)
            .expect("explicit or implicit cell should reopen")
    };
    assert_eq!(at(2, 1)["value"]["error"], "#N/A");
    assert_eq!(at(2, 1)["dataType"], "error");
    assert!(
        at(2, 1)["formula"].is_null(),
        "cached array children are not formulas"
    );
    assert_eq!(
        at(2, 2)["formula"]
            .as_str()
            .map(|text| text.trim_start_matches('=')),
        Some("A3*3"),
        "an empty shared follower is an actual formula record"
    );
}

#[test]
fn array_attribute_xml_is_preserved_and_invalid_managed_attributes_are_not_injected() {
    for attributes in [
        json!({ "t": "shared" }),
        json!({ "ref": "A1:B2" }),
        json!({ "x:foreign": "1" }),
        json!({ "aca": 1 }),
    ] {
        let mut value = model();
        value["sheets"][0]["cells"]["1:1"]["metadata"]["nativeFormula"]["attributes"] = attributes;
        assert!(office_writer::export_xlsx_bytes(&value.to_string()).is_err());
    }
}

fn totals_model() -> Value {
    let mut value = model();
    value["tables"][0]["range"]["endRow"] = json!(2);
    value["tables"][0]["showTotalsRow"] = json!(true);
    value["tables"][0]["columns"][1]["totalsRowFunction"] = json!("custom");
    value["tables"][0]["columns"][1]["totalsRowFormula"] = json!("=SUM(B2)");
    value["tables"][0]["columns"][1]["totalsRowFormulaIsArray"] = json!(true);
    value["sheets"][0]["cells"]["2:1"] = json!({"row":2,"col":1,"formula":"=SUM(B2)","value":20,
        "metadata":{"nativeFormula":{"type":"array","formula":"=SUM(B2)"}}});
    value
}
fn totals_part(bytes: &[u8], name: &str) -> office_io_common::conditional_format_xml::Element {
    use std::io::{Cursor, Read};
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut xml = String::new();
    archive
        .by_name(name)
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    office_io_common::conditional_format_xml::parse(&xml).unwrap()
}

#[test]
fn single_cell_totals_cse_and_table_formula_array_intent_roundtrip_independently_of_the_data_column()
 {
    let bytes = encode(&totals_model());
    let reopened = parsed(&bytes);
    let current = &reopened["payload"]["data"];
    let column = &current["tables"][0]["columns"][1];
    assert_eq!(column["totalsRowFormulaIsArray"], true);
    assert_eq!(column["formulaIsArray"], true);
    let footer = current["sheets"][0]["cells"]
        .as_array()
        .unwrap()
        .iter()
        .find(|cell| cell["row"] == 2 && cell["col"] == 1)
        .unwrap();
    assert_eq!(footer["nativeFormula"]["reference"], "B3");
    assert_eq!(footer["nativeFormula"]["formula"], "=SUM(B2)");
    let table = totals_part(&bytes, "xl/tables/table1.xml");
    let columns = table.child("tableColumns").unwrap();
    assert_eq!(
        columns.children[1].child("totalsRowFormula").unwrap().attrs["array"],
        "1"
    );
}

#[test]
fn explicit_false_totals_array_clears_the_native_type_without_changing_data_cse_or_reviving_old_worksheet_intent()
 {
    let mut value = totals_model();
    let bytes = encode(&value);
    let native = totals_part(&bytes, "xl/tables/table1.xml").render();
    value["tables"][0]["officeSource"] = json!({"partName":"xl/tables/table1.xml","xml":native});
    value["tables"][0]["columns"][1]["totalsRowFormulaIsArray"] = json!(false);
    value["sheets"][0]["cells"]["2:1"]["metadata"] = json!({});
    let output = encode(&value);
    let current = parsed(&output);
    assert_eq!(
        current["payload"]["data"]["tables"][0]["columns"][1]["totalsRowFormulaIsArray"],
        false
    );
    let cells = current["payload"]["data"]["sheets"][0]["cells"]
        .as_array()
        .unwrap();
    assert!(
        cells
            .iter()
            .find(|cell| cell["row"] == 2 && cell["col"] == 1)
            .unwrap()
            .get("nativeFormula")
            .is_none()
    );
    assert!(
        cells
            .iter()
            .find(|cell| cell["row"] == 1 && cell["col"] == 1)
            .unwrap()["nativeFormula"]
            .is_object()
    );
}

#[test]
fn current_external_totals_array_type_and_unmodeled_attributes_are_read_from_the_actual_table_xml()
{
    let bytes = super::rewrite_part(&encode(&totals_model()), "xl/tables/table1.xml", |xml| {
        xml.replace(
            "<totalsRowFormula array=\"1\">",
            "<totalsRowFormula array=\"0\" vendor=\"retained\">",
        )
    });
    let current = parsed(&bytes);
    let column = &current["payload"]["data"]["tables"][0]["columns"][1];
    assert_eq!(column["totalsRowFormulaIsArray"], false);
    assert!(
        current["payload"]["data"]["tables"][0]["officeSource"]["xml"]
            .as_str()
            .unwrap()
            .contains("vendor=\"retained\"")
    );
}

#[test]
fn native_dynamic_arrays_keep_cm_relationship_and_the_actual_current_footprint() {
    use std::io::{Cursor, Read};
    let mut value = model();
    value["tables"] = json!([]);
    value["sheets"][0]["cells"]["1:1"] = json!({ "row":1,"col":1,"formula":"=_xlfn.SEQUENCE(2,1)", "value":1,"cachedDataType":"number",
        "metadata": {"nativeFormula":{"type":"array", "formula":"=_xlfn.SEQUENCE(2,1)","dynamic":{"collapsed":true}},
            "formulaSpill":{"version":1,"rows":2,"columns":1}} });
    value["sheets"][0]["cells"]["2:1"] = json!({"row":2,"col":1,"value":2});
    let bytes = encode(&value);
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes.as_slice())).expect("valid Excel package");
    let mut part = String::new();
    zip.by_name("xl/worksheets/sheet1.xml")
        .expect("worksheet")
        .read_to_string(&mut part)
        .expect("sheet XML");
    assert!(
        part.contains("<c r=\"B2\" cm=\"2\"><f t=\"array\" ref=\"B2:B3\">_xlfn.SEQUENCE(2,1)</f>"),
        "one dynamic anchor owns both results: {part}"
    );
    assert!(
        part.contains("<c r=\"B3\" t=\"n\"><v>2</v></c>"),
        "a plain child cache carries no cm or f: {part}"
    );
    part.clear();
    zip.by_name("xl/_rels/workbook.xml.rels")
        .expect("workbook rels")
        .read_to_string(&mut part)
        .expect("relationship XML");
    assert!(
        part.contains("/sheetMetadata\" Target=\"metadata.xml\""),
        "metadata must be related from the workbook: {part}"
    );
    let reopened = parsed(&bytes);
    assert_eq!(
        cell(&reopened)["nativeFormula"]["dynamicArray"],
        json!({"collapsed":true})
    );
    assert_eq!(cell(&reopened)["nativeFormula"]["reference"], "B2:B3");

    let unresolved = rewrite(&bytes, |xml| xml.replace("cm=\"2\"", "cm=\"12\""));
    let reopened = parsed(&unresolved);
    assert!(
        cell(&reopened)["nativeFormula"]
            .get("dynamicArray")
            .is_none(),
        "invalid indexes are never guessed to be CSE or dynamic"
    );
    assert_eq!(cell(&reopened)["nativeFormula"]["cellMetadataIndex"], 12);
}

#[test]
fn authored_dynamic_expression_reopens_with_a_native_future_prefix_and_live_extent() {
    let mut value = model();
    value["tables"] = json!([]);
    value["sheets"][0]["cells"]["1:1"] = json!({ "row":1,"col":1,"formula":"=SEQUENCE(2,1,7)",
        "value":7, "cachedDataType":"number", "metadata":{"formulaSpill":{"version":1,"rows":2,"columns":1}} });
    value["sheets"][0]["cells"]["2:1"] = json!({"row":2,"col":1,"value":8});
    let bytes = encode(&value);
    let sheet = totals_part(&bytes, "xl/worksheets/sheet1.xml");
    let shape = sheet.render();
    assert!(
        shape.contains("cm=\"1\""),
        "fresh dynamic anchor has a metadata index"
    );
    let reopened = parsed(&bytes);
    let anchor = cell(&reopened);
    assert_eq!(anchor["formula"], "=_xlfn.SEQUENCE(2,1,7)");
    assert_eq!(anchor["nativeFormula"]["reference"], "B2:B3");
    assert_eq!(
        anchor["nativeFormula"]["dynamicArray"],
        json!({"collapsed":false})
    );
    assert_eq!(
        anchor["value"].as_f64(),
        Some(7.0),
        "portability rewrite does not recompute the cache"
    );
}

#[test]
fn blocked_dynamic_anchor_reopens_as_a_single_cell_array_without_claiming_the_obstruction() {
    let mut value = model();
    value["tables"] = json!([]);
    value["sheets"][0]["cells"]["1:1"] = json!({
        "row": 1, "col": 1, "formula": "=SEQUENCE(2)", "value": "#SPILL!",
        "cachedDataType": "error",
        "metadata": {"formulaSpillBlocked": "=SEQUENCE(2)", "formulaError": "#SPILL!"}
    });
    value["sheets"][0]["cells"]["2:1"] = json!({"row": 2, "col": 1, "value": 9});
    value["sheets"][0]["cells"]["3:1"] = json!({
        "row": 3, "col": 1, "formula": "=B2", "value": "#SPILL!", "cachedDataType": "error",
        "metadata": {"formulaError": "#SPILL!", "formulaSpillBlocked": "=SEQUENCE(2)"}
    });
    let bytes = encode(&value);
    let sheet = totals_part(&bytes, "xl/worksheets/sheet1.xml").render();
    assert!(
        sheet.contains(concat!(
            r#"<c cm="1" r="B2" t="e"><f ref="B2" t="array">_xlfn.SEQUENCE(2)</f>"#,
            "<v>#VALUE!</v></c>"
        )),
        "the blocked dynamic anchor keeps its metadata and has a single-cell ref: {sheet}"
    );
    assert!(
        sheet.contains(r#"<c r="B3" t="n"><v>9</v></c>"#)
            && sheet.contains(r#"<c r="B4" t="e"><f>B2</f><v>#VALUE!</v></c>"#),
        "the obstruction and downstream error keep their own cell types: {sheet}"
    );
    let reopened = parsed(&bytes);
    let anchor = cell(&reopened);
    assert_eq!(anchor["nativeFormula"]["reference"], "B2");
    assert_eq!(
        anchor["nativeFormula"]["dynamicArray"],
        json!({"collapsed": false})
    );
}

#[test]
fn spill_consumers_are_native_anchor_calls_and_keep_independent_numeric_caches() {
    use std::io::{Cursor, Read};
    let mut value = model();
    value["tables"] = json!([]);
    value["sheets"][0]["cells"]["1:1"] = json!({
        "row": 1, "col": 1, "formula": "=SEQUENCE(2,1)", "value": 1, "cachedDataType": "number",
        "metadata": { "formulaSpill": { "version": 1, "rows": 2, "columns": 1 } }
    });
    value["sheets"][0]["cells"]["2:1"] = json!({ "row": 2, "col": 1, "value": 2 });
    value["sheets"][0]["cells"]["1:3"] = json!({
        "row": 1, "col": 3, "formula": "=SUM($B$2#)", "value": 3, "cachedDataType": "number"
    });
    value["sheets"][0]["cells"]["2:3"] = json!({
        "row": 2, "col": 3, "formula": "=LET(ptr,B2,SUM(ptr#))", "value": 3, "cachedDataType": "number"
    });
    value["sheets"][0]["cells"]["3:3"] = json!({
        "row": 3, "col": 3, "formula": "=SUM(INDEX(B2:B3,1)#)", "value": 3, "cachedDataType": "number"
    });
    let bytes = encode(&value);
    let mut zip = zip::ZipArchive::new(Cursor::new(&bytes)).unwrap();
    let mut xml = String::new();
    zip.by_name("xl/worksheets/sheet1.xml").unwrap().read_to_string(&mut xml).unwrap();
    assert!(xml.contains("SUM(_xlfn.ANCHORARRAY($B$2))"));
    let local = "_xlfn.LET(_xlpm.ptr,B2,SUM(_xlfn.ANCHORARRAY(_xlpm.ptr)))";
    assert!(xml.contains(local));
    let reopened = parsed(&bytes);
    let indexed = "SUM(_xlfn.ANCHORARRAY(INDEX(B2:B3,1)))";
    assert!(xml.contains(indexed));
    let result = reopened["payload"]["data"]["sheets"][0]["cells"].as_array().unwrap().iter()
        .find(|cell| cell["row"] == 3 && cell["col"] == 3).unwrap();
    assert_eq!(result["formula"].as_str().unwrap().trim_start_matches('='), indexed);
    assert_eq!(result["value"].as_f64(), Some(3.0));
    let lexical = reopened["payload"]["data"]["sheets"][0]["cells"].as_array().unwrap().iter()
        .find(|cell| cell["row"] == 2 && cell["col"] == 3).unwrap();
    assert_eq!(lexical["formula"].as_str().unwrap().trim_start_matches('='), local);
    assert_eq!(lexical["value"].as_f64(), Some(3.0));
    let consumer = reopened["payload"]["data"]["sheets"][0]["cells"].as_array().unwrap().iter()
        .find(|cell| cell["row"] == 1 && cell["col"] == 3).unwrap();
    assert_eq!(consumer["formula"].as_str().unwrap().trim_start_matches('='), "SUM(_xlfn.ANCHORARRAY($B$2))");
    assert_eq!(consumer["value"].as_f64(), Some(3.0));
}
