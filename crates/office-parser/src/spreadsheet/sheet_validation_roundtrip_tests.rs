//! Deferred XLSX fixtures for validation origins, editable attributes and outside edits.

use std::io::{Cursor, Read, Write};

use office_io_common::sheet_validation_source::{MODEL_EXTENSION_URI, MODEL_NAMESPACE};
use serde_json::{Value, json};

use crate::parser::parse_office_bytes;

fn export(rules: Value) -> Vec<u8> {
    office_writer::export_xlsx_bytes(&json!({"kind":"workbook","sheets":[{"id":"data","name":"Data","cells":{},"dataValidations":rules}]}).to_string()).unwrap().0
}
fn parsed(bytes: &[u8]) -> Value { serde_json::to_value(parse_office_bytes(bytes, "validation-roundtrip.xlsx").unwrap()).unwrap() }
fn worksheet(bytes: &[u8]) -> String {
    part(bytes, "xl/worksheets/sheet1.xml")
}
fn part(bytes: &[u8], path: &str) -> String {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut xml = String::new();
    archive.by_name(path).unwrap().read_to_string(&mut xml).unwrap();
    xml
}
fn rewrite(bytes: &[u8], edit: impl Fn(String) -> String) -> Vec<u8> {
    rewrite_part(bytes, "xl/worksheets/sheet1.xml", edit)
}
fn rewrite_part(bytes: &[u8], path: &str, edit: impl Fn(String) -> String) -> Vec<u8> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap(); let name = entry.name().unwrap().into_owned();
        let mut bytes = Vec::new(); entry.read_to_end(&mut bytes).unwrap();
        if name == path { bytes = edit(String::from_utf8(bytes).unwrap()).into_bytes(); }
        writer.start_file(name, options).unwrap(); writer.write_all(&bytes).unwrap();
    }
    writer.finish().unwrap().into_inner()
}
fn remove_model_extension(xml: String) -> String {
    let start = xml.find(&format!("<ext uri=\"{MODEL_EXTENSION_URI}\"")).unwrap();
    let end = start + xml[start..].find("</ext>").unwrap() + "</ext>".len();
    format!("{}{}", &xml[..start], &xml[end..])
}
fn anchored() -> Value {
    json!({"id":"keep-origin","type":"custom","formulaAnchor":{"row":2,"col":2},"formula1":"=IFERROR(A1,0)>0",
        "ranges":[{"startRow":0,"startCol":0,"endRow":0,"endCol":0},{"startRow":3,"startCol":3,"endRow":4,"endCol":3}],
        "allowBlank":false,"showDropDown":false,"showInputMessage":true,"promptTitle":"Input","prompt":"Enter a positive value",
        "showErrorMessage":true,"errorStyle":"warning","errorTitle":"Invalid","error":"Check the referenced value","renderMode":"text",
        "metadata":{"palette":["#112233","#445566"],"future":{"preserve":true}},"vendor":{"key":"retained"}})
}

#[test]
fn original_validation_origin_ranges_and_editable_settings_survive_binary_reopen() {
    let original = anchored(); let bytes = export(json!([original.clone()]));
    let xml = worksheet(&bytes);
    assert!(xml.contains("sqref=\"A1 D4:D5\""));
    assert!(xml.contains("IF(ROW()-2&lt;1,1048577,ROW()-2)"));
    assert_eq!(xml.matches("<dataValidation ").count(), 1);
    let reopened = parsed(&bytes); let restored = &reopened["payload"]["data"]["sheets"][0]["dataValidations"][0];
    for field in ["id","type","ranges","formulaAnchor","formula1","allowBlank","showDropDown","showInputMessage","promptTitle","prompt",
        "showErrorMessage","errorStyle","errorTitle","error","renderMode","metadata","vendor"] { assert_eq!(restored[field], original[field], "{field}"); }
}

#[test]
fn checkbox_multi_selection_and_prompt_only_rules_keep_their_product_types() {
    let rules = json!([
        {"id":"check","type":"checkbox","formula1":"yes","formula2":"no","ranges":[{"startRow":0,"startCol":1,"endRow":3,"endCol":1}],"metadata":{"checkColor":"#123456"}},
        {"id":"multi","type":"listMultiple","formula1":"\"Red,Green\"","formula2":"#ff0000,#00ff00","renderMode":"custom","ranges":[{"startRow":0,"startCol":2,"endRow":3,"endCol":2}]},
        {"id":"any","type":"any","allowBlank":false,"showInputMessage":true,"prompt":"Any value is accepted","ranges":[{"startRow":0,"startCol":3,"endRow":3,"endCol":3}]}
    ]);
    let bytes = export(rules.clone()); let reopened = parsed(&bytes);
    let restored = reopened["payload"]["data"]["sheets"][0]["dataValidations"].as_array().unwrap();
    assert_eq!(restored.len(), 3);
    for (index, original) in rules.as_array().unwrap().iter().enumerate() {
        for field in ["id","type","ranges","formula1","formula2","renderMode","metadata"] {
            if !original[field].is_null() { assert_eq!(restored[index][field], original[field], "{index}: {field}"); }
        }
    }
    assert_eq!(restored[2]["prompt"], "Any value is accepted");
    assert!(worksheet(&bytes).contains("type=\"none\""));
}

#[test]
fn json_inline_choices_write_a_standard_excel_literal_and_preserve_the_author_rule() {
    let labels = vec!["Red", "Green", "Embedded \"quote\""];
    let formula = serde_json::to_string(&labels).unwrap();
    let rule = json!({"id":"json", "type":"list", "formula1":formula, "formula2":"#ff0000,#00ff00,",
        "ranges":[{"startRow":1,"startCol":1,"endRow":1,"endCol":1}]});
    let bytes = export(json!([rule.clone()]));
    assert!(worksheet(&bytes).contains("<formula1>&quot;Red,Green,Embedded &quot;&quot;quote&quot;&quot;&quot;</formula1>"));
    let restored = parsed(&bytes);
    let restored = &restored["payload"]["data"]["sheets"][0]["dataValidations"][0];
    for field in ["id", "type", "formula1", "formula2", "ranges"] {
        assert_eq!(restored[field], rule[field], "{field}");
    }
}

#[test]
fn native_range_formula_and_excel_quote_escaping_reopen_without_the_project_extension() {
    let literal = serde_json::to_string(&["\"Quoted\"", "Red"]).unwrap();
    let rules = json!([
        {"id":"native","type":"list","formula1":"=$A$1:$A$3",
         "ranges":[{"startRow":1,"startCol":1,"endRow":1,"endCol":1}]},
        {"id":"literal","type":"list","formula1":literal,
         "ranges":[{"startRow":1,"startCol":2,"endRow":1,"endCol":2}]}
    ]);
    let bytes = rewrite(&export(rules), remove_model_extension);
    let reopened = parsed(&bytes);
    let rules = reopened["payload"]["data"]["sheets"][0]["dataValidations"].as_array().unwrap();
    let range = rules.iter().find(|rule| rule["ranges"][0]["startCol"] == 1).unwrap();
    let quoted = rules.iter().find(|rule| rule["ranges"][0]["startCol"] == 2).unwrap();
    assert_eq!(range["formula1"], "=$A$1:$A$3");
    assert_eq!(quoted["formula1"], literal);
}

#[test]
fn named_range_preserves_special_choices_and_multiple_values_after_extension_removal() {
    let long = "长".repeat(280);
    let formula = serde_json::to_string(&["Green, dark", "Line\r\nbreak", long.as_str()]).unwrap();
    let selected = serde_json::to_string(&["Green, dark", "Line\r\nbreak"]).unwrap();
    let rule = json!({"id":"special", "type":"listMultiple", "formula1":formula, "formula2":"#00ff00,,",
        "ranges":[{"startRow":1,"startCol":1,"endRow":1,"endCol":1}]});
    let workbook = json!({"kind":"workbook","sheets":[{"id":"data","name":"Data",
        "cells":{"B2":{"value":selected,"dataType":"text"}},"dataValidations":[rule.clone()]}]});
    let (bytes, warnings) = office_writer::export_xlsx_bytes(&workbook.to_string()).unwrap();
    assert!(warnings.iter().any(|warning| warning.code == "XLSX_VALIDATION_SOURCE_RANGES"));
    let workbook_xml = part(&bytes, "xl/workbook.xml");
    assert!(workbook_xml.contains("state=\"veryHidden\""));
    assert!(workbook_xml.contains("!$A$2:$A$4</definedName>"));
    let helper = part(&bytes, "xl/worksheets/sheet2.xml");
    assert!(helper.contains("Green, dark"), "{helper}");
    assert!(helper.contains("Line&#13;\nbreak"));
    assert!(helper.contains(&long));
    assert!(worksheet(&bytes).contains("<formula1>_OfficeStudio_ValidationList_V1_M_"));
    for (rewritten, preserved_colors) in [(bytes.clone(), true), (rewrite(&bytes, remove_model_extension), false)] {
        let reopened = parsed(&rewritten);
        let sheets = reopened["payload"]["data"]["sheets"].as_array().unwrap();
        assert_eq!(sheets.len(), 1, "the clean source sheet is recovered and omitted from the editable workbook");
        let rule_out = &sheets[0]["dataValidations"][0];
        assert_eq!(rule_out["type"], "listMultiple");
        assert_eq!(rule_out["formula1"], rule["formula1"]);
        if preserved_colors { assert_eq!(rule_out["formula2"], rule["formula2"]); }
        assert_eq!(sheets[0]["cells"][0]["value"], selected);
        assert!(reopened["payload"]["data"]["definedNames"].as_array().unwrap().is_empty());
    }
}

#[test]
fn edited_source_cells_keep_the_live_excel_range_and_multiple_kind() {
    let rules = json!([{"id":"special","type":"listMultiple","formula1":"[\"Green, dark\",\"Red\"]",
        "ranges":[{"startRow":1,"startCol":1,"endRow":1,"endCol":1}]}]);
    let bytes = export(rules);
    let changed = rewrite_part(&bytes, "xl/worksheets/sheet2.xml", |xml| {
        xml.replace("Green, dark", "Outside, edited")
    });
    let payload = parsed(&changed);
    let workbook = &payload["payload"]["data"];
    assert_eq!(workbook["sheets"].as_array().unwrap().len(), 2);
    assert_eq!(workbook["sheets"][1]["cells"][1]["value"], "Outside, edited");
    let rule = &workbook["sheets"][0]["dataValidations"][0];
    assert_eq!(rule["type"], "listMultiple");
    assert!(rule["formula1"].as_str().unwrap().starts_with("=_OfficeStudio_ValidationList_"));
    assert_eq!(workbook["definedNames"].as_array().unwrap().len(), 1);
}

#[test]
fn independent_use_of_a_source_name_keeps_the_source_sheet_and_name() {
    let rules = json!([{"id":"special","type":"listMultiple","formula1":"[\"Green, dark\",\"Red\"]",
        "ranges":[{"startRow":1,"startCol":1,"endRow":1,"endCol":1}]}]);
    let bytes = export(rules);
    let name = worksheet(&bytes).split_once("<formula1>").unwrap().1.split_once("</formula1>").unwrap().0.to_owned();
    let changed = rewrite(&bytes, |xml| {
        let empty = "<sheetData></sheetData>";
        assert!(xml.contains(empty), "fixture workbook has no existing target cells");
        let formula = format!("<sheetData><row r=\"1\"><c r=\"A1\"><f>COUNTA({name})</f><v>2</v></c></row></sheetData>");
        xml.replace(empty, &formula)
    });
    let payload = parsed(&changed);
    let workbook = &payload["payload"]["data"];
    assert_eq!(workbook["sheets"].as_array().unwrap().len(), 2);
    assert_eq!(workbook["definedNames"][0]["name"], name);
    assert_eq!(workbook["sheets"][0]["dataValidations"][0]["formula1"], format!("={name}"));
}

#[test]
fn externally_changed_standard_formula_invalidates_the_original_model_snapshot() {
    let bytes = export(json!([anchored()]));
    let changed = rewrite(&bytes, |xml| {
        let start = xml.find("<dataValidations ").unwrap(); let end = start + xml[start..].find("</dataValidations>").unwrap();
        format!("{}{}{}", &xml[..start], xml[start..end].replace("&gt;0</formula1>", "&gt;10</formula1>"), &xml[end..])
    });
    let reopened = parsed(&changed); let rules = reopened["payload"]["data"]["sheets"][0]["dataValidations"].as_array().unwrap();
    assert_eq!(rules.len(), 2, "standard disjoint ranges are supplied by the imported reader");
    for rule in rules {
        assert!(rule["formula1"].as_str().unwrap().ends_with(">10"));
        assert_eq!(rule["formulaAnchor"], json!({"row":0,"col":0}));
        assert_ne!(rule["id"], "keep-origin");
    }
    assert!(reopened["diagnostics"]["warnings"].as_array().unwrap().iter().any(|warning| warning.as_str().is_some_and(|warning| warning.contains("stale validation"))));
}

#[test]
fn removing_project_metadata_keeps_the_real_standard_formula_and_shared_origin() {
    let bytes = rewrite(&export(json!([anchored()])), remove_model_extension);
    let reopened = parsed(&bytes); let rules = reopened["payload"]["data"]["sheets"][0]["dataValidations"].as_array().unwrap();
    assert_eq!(rules.len(), 2);
    assert_eq!(rules[0]["formula1"], rules[1]["formula1"]);
    assert!(rules[1]["formula1"].as_str().unwrap().contains("INDEX("));
    assert_eq!(rules[1]["formulaAnchor"], json!({"row":0,"col":0}));
}

#[test]
fn ordinary_office_none_type_reopens_as_an_any_value_prompt_without_the_project_extension() {
    let rules = json!([{"id":"any","type":"any","showInputMessage":true,"promptTitle":"Guidance","prompt":"Use any content",
        "ranges":[{"startRow":1,"startCol":1,"endRow":2,"endCol":1}]}]);
    let bytes = rewrite(&export(rules), remove_model_extension);
    let reopened = parsed(&bytes); let restored = &reopened["payload"]["data"]["sheets"][0]["dataValidations"];
    assert_eq!(restored.as_array().unwrap().len(), 1); assert_eq!(restored[0]["type"], "any");
    assert_eq!(restored[0]["promptTitle"], "Guidance"); assert_eq!(restored[0]["prompt"], "Use any content");
    assert_eq!(restored[0]["showInputMessage"], true);
}

#[test]
fn invalid_trusted_validation_metadata_rejects_import_instead_of_dropping_model_settings() {
    let bytes = rewrite(&export(json!([anchored()])), |xml| {
        let mut root = office_io_common::conditional_format_xml::parse(&xml).unwrap();
        let extension = root.child_mut("extLst").unwrap().children.iter_mut()
            .find(|node| node.attribute_ns("", "uri") == Some(MODEL_EXTENSION_URI)).unwrap();
        let state = extension.children.iter_mut().find(|node| node.is(MODEL_NAMESPACE, "validationState")).unwrap();
        let mut model: Value = serde_json::from_str(&state.text).unwrap();
        model[0]["formulaAnchor"]["row"] = json!(1_048_576); state.set_text(model.to_string());
        root.render()
    });
    let error = parse_office_bytes(&bytes, "invalid-validation-model.xlsx").unwrap_err();
    assert!(matches!(error.error.code, crate::model::ParseErrorCode::InvalidOfficeFile), "a damaged validation source must reject the file");
    assert!(error.error.details.as_deref().unwrap().contains("DV_SOURCE_MODEL_INVALID"));
}
