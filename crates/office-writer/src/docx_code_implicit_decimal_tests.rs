//! Deferred implicit native table-cell decimal and physical-line contracts.
use super::code_decimal_bars_tests::stop;
use super::code_tabs_tests::{export, model, native, part};
use serde_json::json;

#[test]
fn a_proven_single_line_decimal_cell_keeps_its_native_implicit_tab_without_fabricating_a_character()
{
    let mut input = model("123.45 kg");
    native(&mut input);
    stop(&mut input, "decimal", 1800);
    let before = input.clone();
    let (bytes, warnings) = export(&input);
    assert!(
        !warnings
            .iter()
            .any(|warning| warning.code == "DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED")
    );
    assert_eq!(input, before);
    let xml = part(&bytes, "word/document.xml");
    assert!(
        xml.contains("w:val=\"decimal\"")
            && xml.contains("w:pos=\"1800\"")
            && xml.contains("123.45 kg")
    );
    assert!(!xml.contains("<w:tab/>"));
}

#[test]
fn implicit_decimal_anchors_retain_native_positions_after_font_size_and_code_tab_configuration_changes()
 {
    let mut input = model("123.45 kg");
    native(&mut input);
    stop(&mut input, "decimal", 1800);
    input["blocks"][0]["code"]["tabSize"] = json!(8);
    input["blocks"][0]["children"][0]["runs"][0]["fontSize"] = json!(24);
    input["blocks"][0]["children"][0]["runs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"text":" and 67","fontFamily":"Courier New","fontSize":10}));
    let (bytes, warnings) = export(&input);
    assert!(!warnings.iter().any(|warning| matches!(
        warning.code,
        "DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED" | "DOCX_CODE_TAB_METRICS_MISSING"
    )));
    let xml = part(&bytes, "word/document.xml");
    assert!(
        xml.contains("w:pos=\"1800\"")
            && xml.contains("Courier New")
            && xml.contains("w:sz w:val=\"48\"")
    );
    assert!(!xml.contains("<w:tab/>"));
}

#[test]
fn unproven_raw_carriage_return_and_empty_implicit_cells_keep_their_precise_remaining_diagnostic() {
    for text in ["123.45 kg", "123.45 kg\r67.89 kg", ""] {
        let mut input = model(text);
        native(&mut input);
        stop(&mut input, "decimal", 1800);
        if !text.is_empty() && !text.contains('\r') {
            input["blocks"][0]["children"][0]["metadata"]
                .as_object_mut()
                .unwrap()
                .remove("officeCodeTabSource");
        }
        let (bytes, warnings) = export(&input);
        assert!(
            warnings
                .iter()
                .any(|warning| warning.code == "DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED")
        );
        assert!(part(&bytes, "word/document.xml").contains("w:val=\"decimal\""));
    }
}

#[test]
fn both_native_manual_break_forms_preserve_a_single_stop_without_materializing_automatic_tabs() {
    for line_break in ["\n", "\u{2028}"] {
        let mut input = model(&format!("123.45 kg{line_break}67.89 kg"));
        native(&mut input);
        stop(&mut input, "decimal", 1800);
        let before = input.clone();
        let (bytes, warnings) = export(&input);
        assert_eq!(input, before);
        assert!(!warnings.iter().any(|warning| matches!(
            warning.code,
            "DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED" | "DOCX_CODE_TAB_METRICS_MISSING"
        )));
        let xml = part(&bytes, "word/document.xml");
        assert!(xml.contains("123.45 kg") && xml.contains("67.89 kg") && xml.contains("<w:br/>"));
        assert!(xml.contains("w:val=\"decimal\"") && xml.contains("w:pos=\"1800\""));
        assert!(!xml.contains("<w:tab/>"));
    }
}

#[test]
fn wrapped_multiline_code_keeps_its_real_breaks_font_changes_and_native_decimal_properties() {
    let mut input = model("123.4567890123456789\n67.89 kg");
    native(&mut input);
    stop(&mut input, "decimal", 1800);
    input["blocks"][0]["code"]["wrap"] = json!(true);
    input["blocks"][0]["code"]["tabSize"] = json!(8);
    input["blocks"][0]["children"][0]["runs"][0]["fontSize"] = json!(24);
    let (bytes, warnings) = export(&input);
    assert!(!warnings.iter().any(|warning| matches!(
        warning.code,
        "DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED" | "DOCX_CODE_TAB_METRICS_MISSING"
    )));
    let xml = part(&bytes, "word/document.xml");
    assert!(xml.contains("w:val=\"decimal\"") && xml.contains("w:sz w:val=\"48\""));
    assert!(!xml.contains("<w:tab/>"));
}

#[test]
fn an_implicit_fill_is_preserved_with_its_remaining_canvas_diagnostic_after_multiline_mapping() {
    let mut input = model("123.45 kg\n67.89 kg");
    native(&mut input);
    stop(&mut input, "decimal", 1800);
    let metadata = &mut input["blocks"][0]["children"][0]["metadata"];
    metadata["source"]["details"]["style"]["tabStops"][0]["leader"] = json!("dot");
    metadata["officeCodeTabSource"]["stops"][0]["leader"] = json!("dot");
    let xml = metadata["source"]["details"]["sourceFormat"]["propertiesXml"]
        .as_str()
        .unwrap()
        .replace("w:val=\"decimal\"", "w:val=\"decimal\" w:leader=\"dot\"");
    metadata["source"]["details"]["sourceFormat"]["propertiesXml"] = json!(xml);
    let (bytes, warnings) = export(&input);
    assert!(
        warnings
            .iter()
            .any(|warning| warning.code == "DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED")
    );
    let xml = part(&bytes, "word/document.xml");
    assert!(xml.contains("w:leader=\"dot\"") && xml.contains("<w:br/>"));
    assert!(!xml.contains("<w:tab/>"));
}
