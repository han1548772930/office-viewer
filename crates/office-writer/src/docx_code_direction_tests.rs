//! Deferred source/direction writer contracts. Complete RTL shaping remains explicit.
use super::code_tabs_tests::{export, metric, model, native, part};
use serde_json::{Value, json};

fn direction(input: &mut Value, alignment: &str, rtl: bool) {
    let metadata = &mut input["blocks"][0]["children"][0]["metadata"];
    let stops = json!([{"alignment":alignment,"leader":"none","positionTwips":900}]);
    metadata["source"]["details"]["officeParagraphTabs"] =
        json!({"version":1,"direction":if rtl{"rtl"}else{"ltr"},"stops":stops});
    metadata["officeCodeTabSource"]["stops"] = stops;
    metadata["officeCodeTabSource"]["direction"] = json!(if rtl { "rtl" } else { "ltr" });
    let mut xml = metadata["source"]["details"]["sourceFormat"]["propertiesXml"]
        .as_str()
        .unwrap()
        .replace("w:val=\"left\"", &format!("w:val=\"{alignment}\""));
    if rtl {
        xml = xml.replace("<w:tabs", "<w:bidi/><w:tabs");
    }
    metadata["source"]["details"]["sourceFormat"]["propertiesXml"] = json!(xml);
}

#[test]
fn current_ltr_start_and_end_properties_survive_without_a_false_canvas_warning() {
    for alignment in ["start", "end"] {
        let mut input = model("i\tAB");
        native(&mut input);
        direction(&mut input, alignment, false);
        let (bytes, warnings) = export(&input);
        assert!(!warnings.iter().any(|warning| matches!(
            warning.code,
            "DOCX_CODE_NATIVE_TABS_CANVAS_DIFFERENCE"
                | "DOCX_CODE_TAB_METRICS_MISSING"
                | "DOCX_CODE_RTL_TABS_UNMAPPED"
        )));
        assert!(part(&bytes, "word/document.xml").contains(&format!("w:val=\"{alignment}\"")));
    }
}

#[test]
fn actual_rtl_source_is_retained_with_a_specific_unmapped_geometry_diagnostic() {
    let mut input = model("i\tAB");
    native(&mut input);
    direction(&mut input, "end", true);
    input["blocks"][0]["code"]["tabSize"] = json!(8);
    input["blocks"][0]["children"][0]["runs"][0]["fontSize"] = json!(24);
    let (bytes, warnings) = export(&input);
    assert!(
        warnings
            .iter()
            .any(|warning| warning.code == "DOCX_CODE_RTL_TABS_UNMAPPED")
    );
    assert!(
        !warnings
            .iter()
            .any(|warning| warning.code == "DOCX_CODE_TAB_METRICS_MISSING")
    );
    let xml = part(&bytes, "word/document.xml");
    assert!(
        xml.contains("<w:bidi") && xml.contains("w:val=\"end\"") && xml.contains("w:pos=\"900\"")
    );
    assert!(!xml.contains("w:pos=\"960\""));
}

#[test]
fn legacy_raw_rtl_properties_reject_an_ltr_measurement_instead_of_replacing_their_stops() {
    let mut input = model("i\tAB");
    native(&mut input);
    direction(&mut input, "end", true);
    input["blocks"][0]["children"][0]["metadata"]["source"]["details"]
        .as_object_mut()
        .unwrap()
        .remove("officeParagraphTabs");
    input["blocks"][0]["children"][0]["metadata"]
        .as_object_mut()
        .unwrap()
        .remove("officeCodeTabSource");
    metric(&mut input, 24.0, 96.0);
    let before = input.clone();
    let error = crate::export_docx_bytes(&input.to_string()).unwrap_err();
    assert!(
        error
            .message
            .contains("DOCX_CODE_RTL_TAB_METRICS_INCOMPATIBLE")
    );
    assert_eq!(input, before);
}

#[test]
fn a_current_native_unknown_alignment_does_not_disappear_behind_the_duke_enum() {
    let mut input = model("i\tAB");
    native(&mut input);
    direction(&mut input, "num", false);
    let (bytes, warnings) = export(&input);
    assert!(
        warnings
            .iter()
            .any(|warning| warning.code == "DOCX_CODE_NATIVE_TABS_CANVAS_DIFFERENCE")
    );
    assert!(part(&bytes, "word/document.xml").contains("w:val=\"num\""));
}
