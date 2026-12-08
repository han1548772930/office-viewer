use office_io_common::conditional_format_xml;
use serde_json::json;

const NATIVE_REBIND_ID: &str = "office-sheet-1";
const LEGACY_DIAGNOSTIC: &str = "SHEET_PRINT_NATIVE_MULTI_PAGE_FIT";

#[test]
fn native_multi_page_fit_retains_exact_targets_and_can_be_edited() {
    let authored = super::encode(&super::model());
    let authored = super::remove_source(&authored);
    let bytes = super::edit_text(&authored, "xl/worksheets/sheet1.xml", |xml| {
        xml.replace("fitToWidth=\"1\"", "fitToWidth=\"2\"")
            .replace("fitToHeight=\"0\"", "fitToHeight=\"3\"")
    });
    let imported = super::payload(&bytes);
    let source = &imported["printSettings"]["sheets"][0];
    let layout = &source["baseline"]["layout"];
    assert_eq!(layout["scale"], "FitPages");
    assert_eq!(layout["fitToPages"], json!({"width": 2, "height": 3}));
    assert!(
        !source["unresolved"]
            .as_array()
            .expect("native diagnostics")
            .iter()
            .any(|code| code == LEGACY_DIAGNOSTIC),
        "supported counts must not block preview"
    );

    let mut changed = super::model_from_print_import(&imported);
    changed["printSettings"]["sheets"][NATIVE_REBIND_ID]["layout"]["fitToPages"] =
        json!({"width": 0, "height": 4});
    let saved = super::encode(&changed);
    let xml = super::text(&saved, "xl/worksheets/sheet1.xml");
    let sheet = conditional_format_xml::parse(&xml).expect("well-formed worksheet");
    let setup = sheet.child("pageSetup").expect("native page setup");
    assert_eq!(setup.attribute_ns("", "fitToWidth"), Some("0"));
    assert_eq!(setup.attribute_ns("", "fitToHeight"), Some("4"));
    assert_eq!(setup.attribute_ns("", "scale"), None);
    assert_eq!(
        super::payload(&saved)["printSettings"]["settings"],
        changed["printSettings"]
    );
}

#[test]
fn recognizes_native_fit_counts_in_fresh_older_print_sidecars() {
    let authored = super::remove_source(&super::encode(&super::model()));
    let bytes = super::edit_text(&authored, "xl/worksheets/sheet1.xml", |xml| {
        xml.replace("fitToWidth=\"1\"", "fitToWidth=\"3\"")
    });
    let imported = super::payload(&bytes);
    let mut old = super::model_from_print_import(&imported);
    let previous_layout = &mut old["printSettings"]["sheets"][NATIVE_REBIND_ID]["layout"];
    previous_layout["scale"] = json!("FitWidth");
    previous_layout
        .as_object_mut()
        .expect("old layout")
        .remove("fitToPages");
    let previous_layout = previous_layout.clone();
    let print_source = &mut old["sheets"][0]["metadata"]["printOfficeSource"];
    print_source["baseline"]["layout"] = previous_layout;
    print_source["unresolved"] = json!([LEGACY_DIAGNOSTIC]);
    let saved = super::encode(&old);
    let reopened = super::payload(&saved);
    let print = &reopened["printSettings"];
    let restored = &print["settings"]["sheets"][NATIVE_REBIND_ID]["layout"];
    assert_eq!(restored["scale"], "FitPages");
    assert_eq!(restored["fitToPages"], json!({"width": 3, "height": 0}));
    assert_eq!(print["sheets"][0]["unresolved"], json!([]));
    assert_eq!(print["retainedAuthors"], json!([]));
}

#[test]
fn native_zero_by_zero_uses_fixed_scale_and_omitted_fit_counts_default_to_one() {
    let original = super::remove_source(&super::encode(&super::model()));
    let zero = super::edit_text(&original, "xl/worksheets/sheet1.xml", |xml| {
        xml.replace("fitToWidth=\"1\"", "fitToWidth=\"0\" scale=\"75\"")
    });
    let print = super::payload(&zero)["printSettings"]["settings"].clone();
    let layout = &print["sheets"][NATIVE_REBIND_ID]["layout"];
    assert_eq!(layout["scale"], "Custom");
    assert_eq!(layout["customScale"], 0.75);
    let omitted = super::edit_text(&original, "xl/worksheets/sheet1.xml", |xml| {
        xml.replace(" fitToWidth=\"1\"", "")
            .replace(" fitToHeight=\"0\"", "")
    });
    assert_eq!(
        super::payload(&omitted)["printSettings"]["settings"]["sheets"][NATIVE_REBIND_ID]["layout"]
            ["scale"],
        "FitPage"
    );
}
