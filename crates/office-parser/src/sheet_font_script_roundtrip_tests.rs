//! Deferred native XLSX drafts. No runtime or Office acceptance has been performed.
use std::io::{Cursor, Read, Write};
use serde_json::{Value, json};
use crate::parser::parse_office_bytes;

fn write(cells: Value) -> Vec<u8> {
    office_writer::export_xlsx_bytes(&json!({ "kind": "workbook", "sheets": [
        { "id": "script", "name": "Script", "cells": cells }
    ] }).to_string()).expect("export scripted cells").0
}
fn part(bytes: &[u8], name: &str) -> String {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).expect("XLSX ZIP");
    let mut xml = String::new(); zip.by_name(name).unwrap().read_to_string(&mut xml).unwrap(); xml
}
fn native_only(bytes: &[u8]) -> Vec<u8> {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..zip.len() {
        let mut entry = zip.by_index(index).unwrap();
        let name = entry.name().unwrap().into_owned();
        let mut data = Vec::new(); entry.read_to_end(&mut data).unwrap();
        if name.ends_with(".xml") {
            let mut xml = String::from_utf8(data).unwrap();
            while let Some(start) = xml.find("<extLst") {
                let end = start + xml[start..].find("</extLst>").expect("complete extension list") + "</extLst>".len();
                xml.replace_range(start..end, "");
            }
            data = xml.into_bytes();
        }
        output.start_file(name, zip::write::SimpleFileOptions::default()).unwrap();
        output.write_all(&data).unwrap();
    }
    output.finish().unwrap().into_inner()
}
fn cells(bytes: &[u8]) -> Vec<Value> {
    let parsed = serde_json::to_value(parse_office_bytes(bytes, "font-script.xlsx").unwrap()).unwrap();
    parsed["payload"]["data"]["sheets"][0]["cells"].as_array().unwrap().clone()
}
fn cell(cells: &[Value], row: u32) -> &Value { cells.iter().find(|cell| cell["row"] == row && cell["col"] == 0).unwrap() }

#[test]
fn native_cell_font_scripts_survive_without_project_extensions() {
    let source = json!({
        "A1": { "value": "2", "style": { "font": { "family": "Aptos", "size": 18, "script": "superscript" } } },
        "A2": { "value": "3", "style": { "font": { "family": "Aptos", "size": 18, "script": "subscript" } } },
        "A3": { "value": "4", "style": { "font": { "family": "Aptos", "size": 18, "script": "baseline" } } }
    });
    let bytes = native_only(&write(source));
    let styles = part(&bytes, "xl/styles.xml");
    assert!(styles.contains("<vertAlign val=\"superscript\"/>"));
    assert!(styles.contains("<vertAlign val=\"subscript\"/>"));
    assert!(!part(&bytes, "xl/worksheets/sheet1.xml").contains("<extLst"));
    let parsed = cells(&bytes);
    for (row, script) in [(0, "superscript"), (1, "subscript"), (2, "baseline")] {
        assert_eq!(cell(&parsed, row)["style"]["font"]["script"], script);
        assert_eq!(cell(&parsed, row)["style"]["font"]["sizePt"], 18);
    }
}

#[test]
fn rich_baseline_and_false_marks_override_a_scripted_parent_font_natively() {
    let bytes = native_only(&write(json!({ "A1": { "value": "x2", "style": { "font": {
        "family": "Aptos", "size": 18, "script": "superscript", "bold": true, "italic": true, "underline": true, "strike": true
    } }, "richText": [
        { "text": "x", "font": { "script": "baseline", "bold": false, "italic": false, "underline": false, "strike": false } },
        { "text": "2" }
    ] } })));
    let xml = part(&bytes, "xl/worksheets/sheet1.xml");
    for expected in ["<vertAlign val=\"baseline\"/>", "<b val=\"0\"/>", "<i val=\"0\"/>", "<u val=\"none\"/>", "<strike val=\"0\"/>"] {
        assert!(xml.contains(expected), "missing explicit native override: {expected}");
    }
    let parsed = cells(&bytes); let runs = &cell(&parsed, 0)["richText"];
    assert_eq!(runs[0]["font"]["script"], "baseline");
    for name in ["bold", "italic", "underline", "strikethrough"] { assert_eq!(runs[0]["font"][name], false); }
    assert_eq!(runs[1]["font"]["script"], "superscript");
    assert_eq!(runs[1]["font"]["sizePt"], 18);
    assert_eq!(cell(&parsed, 0)["value"], "x2");
}

#[test]
fn native_rich_aliases_and_null_fallback_share_the_frontend_contract() {
    let bytes = native_only(&write(json!({ "A1": { "value": "abcd", "richText": [
        { "text": "a", "fontScript": "superscript" }, { "text": "b", "verticalAlign": "sub" },
        { "text": "c", "va": 1 }, { "text": "d", "fontScript": null, "font": { "script": "subscript" } }
    ] } })));
    let parsed = cells(&bytes); let runs = &cell(&parsed, 0)["richText"];
    for (index, script) in ["superscript", "subscript", "baseline", "subscript"].iter().enumerate() {
        assert_eq!(runs[index]["font"]["script"], *script);
    }
}

#[test]
fn scripted_numeric_and_formula_cells_keep_native_values_and_formulas() {
    let bytes = native_only(&write(json!({
        "A1": { "value": 2, "dataType": "number", "style": { "font": { "script": "superscript", "size": 12 } } },
        "A2": { "value": 3, "formula": "=1+2", "dataType": "formula", "cachedDataType": "number", "style": { "font": { "script": "subscript", "size": 12 } } }
    })));
    let parsed = cells(&bytes);
    assert_eq!(cell(&parsed, 0)["value"].as_f64(), Some(2.0));
    assert_eq!(cell(&parsed, 1)["value"].as_f64(), Some(3.0));
    assert!(cell(&parsed, 1)["formula"].as_str().unwrap().ends_with("1+2"));
    assert_eq!(cell(&parsed, 0)["style"]["font"]["script"], "superscript");
    assert_eq!(cell(&parsed, 1)["style"]["font"]["script"], "subscript");
}

#[test]
fn malformed_font_scripts_fail_before_dynamic_cell_decoding_can_drop_them() {
    for source in [
        json!({ "A1": { "value": "x", "style": { "font": { "script": "invalid" } } } }),
        json!({ "A1": { "value": "x", "richText": [{ "text": "x", "va": 4 }] } }),
        json!({ "A1": { "value": "x", "richText": [{ "text": "x", "font": { "script": false } }] } })
    ] {
        let result = office_writer::export_xlsx_bytes(&json!({ "kind": "workbook", "sheets": [
            { "id": "script", "name": "Script", "cells": source }
        ] }).to_string());
        assert!(result.is_err(), "invalid script must not silently omit a cell");
    }
}
