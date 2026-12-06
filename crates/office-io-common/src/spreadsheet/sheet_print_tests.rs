//! Deferred pure print contract tests. None of these tests has been run.
use super::*;

#[test]
fn author_defaults_use_finite_json_css_pixels_and_the_fixed_print_scope() {
    let settings = normalize(json!({"version":1})).unwrap();
    assert_eq!(settings["layout"]["area"],"CurrentSheet"); assert_eq!(settings["layout"]["maxRowsEachPage"],Value::Null);
    assert_eq!(paper_pixels(&settings["layout"]),(794.0,1124.0)); assert_eq!(effective_margins(&settings["layout"]),[56.0,53.0,56.0,53.0]);
    assert_eq!(normalize(settings.clone()).unwrap(),settings);
}
#[test]
fn author_unknown_fields_invalid_numbers_and_scope_overrides_are_rejected() {
    for value in [json!({"version":2}),json!({"version":1,"extra":true}),json!({"version":1,"layout":{"scale":"fit"}}),
        json!({"version":1,"layout":{"customScale":0}}),json!({"version":1,"layout":{"freeze":["Row","Row"]}}),
        json!({"version":1,"sheets":{"s":{"layout":{"area":"Workbook"}}}}),json!({"version":1,"sheets":{"s":{"render":[]}}})] {
        assert!(normalize(value).is_err());
    }
}
#[test]
fn ranges_titles_and_breaks_validate_full_native_limits_without_materializing_cells() {
    let value = json!({"version":1,"sheets":{"s":{"printAreas":[{"startRow":0,"endRow":1048575,"startCol":0,"endCol":16383}],
        "repeatRows":{"start":0,"end":1048575},"repeatColumns":{"start":0,"end":16383},"rowBreaks":[1,1048575],"columnBreaks":[1,16383]}}});
    assert!(normalize(value.clone()).is_ok());
    let mut invalid = value; invalid["sheets"]["s"]["columnBreaks"] = json!([16384]); assert!(normalize(invalid).is_err());
}
#[test]
fn physical_orientation_and_margins_preserve_a_positive_printable_page() {
    let value = normalize_layout(&json!({"paperSize":"Letter","direction":"Landscape","margin":"Custom","marginCustom":{"top":20,"bottom":30,"left":40,"right":50}})).unwrap();
    assert_eq!(paper_pixels(&value),(1056.0,816.0));
    assert!(normalize_layout(&json!({"margin":"Custom","marginCustom":{"top":900,"bottom":900,"left":0,"right":0}})).is_err());
}
#[test]
fn selected_metadata_uses_real_worksheet_paths_and_ignores_lookalike_extensions() {
    let xml = format!(r#"<worksheet xmlns="{MAIN_NAMESPACE}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetData><row><c><v>content</v></c></row></sheetData><pageSetup orientation="landscape"/><extLst><ext><pageSetup orientation="portrait"/></ext></extLst></worksheet>"#);
    let native = read_worksheet(std::io::Cursor::new(xml)).unwrap(); assert_eq!(native.nodes.len(),2);
    assert_eq!(native.node("pageSetup").unwrap().unwrap().attribute_ns("","orientation"),Some("landscape"));
    assert!(read_worksheet(std::io::Cursor::new(format!(r#"<worksheet xmlns="{MAIN_NAMESPACE}"><pageSetup/><pageSetup/></worksheet>"#))).is_err());
}
#[test]
fn native_fingerprint_ignores_prefixes_and_cell_data_but_tracks_print_fields() {
    let native = |text: &str| read_worksheet(std::io::Cursor::new(text)).unwrap();
    let first = native(&format!(r#"<worksheet xmlns="{MAIN_NAMESPACE}"><pageMargins left="1" right="2"/><sheetData/></worksheet>"#));
    let same = native(&format!(r#"<s:worksheet xmlns:s="{MAIN_NAMESPACE}"><s:sheetData><s:row/></s:sheetData><s:pageMargins right="2" left="1"/></s:worksheet>"#));
    assert_eq!(first.fingerprint().unwrap(),same.fingerprint().unwrap());
    let other = native(&format!(r#"<worksheet xmlns="{MAIN_NAMESPACE}"><pageMargins left="3" right="2"/></worksheet>"#)); assert_ne!(first.fingerprint().unwrap(),other.fingerprint().unwrap());
}
#[test]
fn large_cell_text_does_not_spend_the_print_metadata_tree_budget() {
    let source = format!("<worksheet xmlns=\"{MAIN_NAMESPACE}\"><sheetData><row><c><v>{}</v></c></row></sheetData><pageSetup paperSize=\"9\"/></worksheet>","x".repeat(17 * 1024 * 1024));
    let native = read_worksheet(std::io::Cursor::new(source)).unwrap(); assert_eq!(native.nodes.len(),1);
}
#[test]
fn source_json_entities_unicode_and_literal_ampersands_roundtrip_without_xml_injection() {
    let mut author = normalize(json!({"version":1})).unwrap(); author["render"]["headerFooterSetting"]["topLeft"] = json!("A & B <x> \" ' 😀 \\u0000");
    let source = PrintSource {version:1,author,projections:vec![PrintProjection {office_sheet_id:37,author_sheet_id:"source".into(),fingerprint:"0123456789abcdef".into(),unresolved:Vec::new()}],retained_authors:Vec::new()};
    let output = source.to_xml().unwrap(); assert_eq!(PrintSource::from_xml(&output).unwrap().author,source.author);
    assert!(PrintSource::from_xml(&output.replacen("version=\"1\"","version=\"2\"",1)).is_err());
}
#[test]
fn source_duplicate_native_ids_and_foreign_native_fragments_are_rejected() {
    let mut native = NativePrint::empty(); native.nodes.insert("pageSetup".into(),"<pageSetup xmlns=\"urn:foreign\"/>".into()); assert!(native.validate().is_err());
    let projection = || PrintProjection {office_sheet_id:1,author_sheet_id:"s".into(),fingerprint:"0123456789abcdef".into(),unresolved:Vec::new()};
    let source = PrintSource {version:1,author:normalize(json!({"version":1})).unwrap(),projections:vec![projection(),projection()],retained_authors:Vec::new()}; assert!(source.validate().is_err());
}
#[test]
fn projection_baselines_do_not_clone_global_targets_or_watermark_media_per_sheet() {
    let raw = json!({"gridlines":true,"watermark":{"resource":"media"}});
    let baseline = projection_config(&raw,None,&["watermark"]); assert_eq!(baseline,json!({"gridlines":true})); assert!(raw.get("watermark").is_some());
}
