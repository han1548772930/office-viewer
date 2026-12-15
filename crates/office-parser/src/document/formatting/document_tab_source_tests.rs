//! Deferred native paragraph/style-chain source contracts.
use super::{Styles, read};
use serde_json::json;
use std::collections::BTreeMap;

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
fn parse(body: &str, styles: &Styles) -> serde_json::Value {
    let xml = format!("<w:p xmlns:w=\"{W}\">{body}<w:r><w:t>current text</w:t></w:r></w:p>");
    let root = crate::document_format_sidecar::parse_xml(&xml).unwrap();
    read(&root, &xml, &BTreeMap::new(), styles, None, None)
        .unwrap()
        .unwrap()
}

#[test]
fn actual_start_end_and_unknown_leaders_do_not_become_a_fabricated_left_stop() {
    let value = parse(
        "<w:pPr><w:tabs><w:tab w:val=\"start\" w:pos=\"300\"/><w:tab w:val=\"end\" w:leader=\"heavy\" w:pos=\"900\"/></w:tabs></w:pPr>",
        &Styles::default(),
    );
    assert_eq!(value["direction"], "ltr");
    assert_eq!(value["stops"][0]["alignment"], "start");
    assert_eq!(value["stops"][1]["alignment"], "end");
    assert_eq!(value["stops"][1]["leader"], "heavy");
    assert!(!value.to_string().contains("current text"));
}

#[test]
fn inherited_bidi_and_tabs_resolve_through_defaults_based_on_and_current_direct_clears() {
    let xml = format!(
        "<w:styles xmlns:w=\"{W}\"><w:docDefaults><w:pPrDefault><w:pPr><w:bidi/><w:tabs><w:tab w:val=\"start\" w:pos=\"300\"/></w:tabs></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type=\"paragraph\" w:styleId=\"Base\"><w:pPr><w:tabs><w:tab w:val=\"end\" w:pos=\"900\"/></w:tabs></w:pPr></w:style><w:style w:type=\"paragraph\" w:styleId=\"Child\"><w:basedOn w:val=\"Base\"/><w:pPr><w:tabs><w:tab w:val=\"center\" w:pos=\"1200\"/></w:tabs></w:pPr></w:style></w:styles>"
    );
    let styles = Styles::from_xml(&xml).unwrap();
    let value = parse(
        "<w:pPr><w:pStyle w:val=\"Child\"/><w:bidi w:val=\"0\"/><w:tabs><w:tab w:val=\"clear\" w:pos=\"300\"/><w:tab w:val=\"start\" w:pos=\"1500\"/></w:tabs></w:pPr>",
        &styles,
    );
    assert_eq!(value["direction"], "ltr");
    assert_eq!(
        value["stops"]
            .as_array()
            .unwrap()
            .iter()
            .map(|stop| stop["positionTwips"].as_i64().unwrap())
            .collect::<Vec<_>>(),
        vec![900, 1200, 1500]
    );
    assert_eq!(value["stops"][0]["alignment"], "end");
}

#[test]
fn the_real_default_paragraph_style_supplies_direction_without_guessing_from_run_language() {
    let styles=Styles::from_xml(&format!("<w:styles xmlns:w=\"{W}\"><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"BodyRTL\"><w:pPr><w:bidi/><w:tabs><w:tab w:val=\"end\" w:pos=\"900\"/></w:tabs></w:pPr></w:style></w:styles>")).unwrap();
    assert_eq!(parse("", &styles)["direction"], "rtl");
    assert_eq!(
        parse("<w:pPr><w:bidi w:val=\"false\"/></w:pPr>", &styles)["direction"],
        "ltr"
    );
}

#[test]
fn cyclic_duplicate_and_invalid_native_style_values_are_explicit_errors() {
    for styles in [
        format!(
            "<w:styles xmlns:w=\"{W}\"><w:style w:type=\"paragraph\" w:styleId=\"A\"><w:pPr><w:bidi w:val=\"maybe\"/></w:pPr></w:style></w:styles>"
        ),
        format!(
            "<w:styles xmlns:w=\"{W}\"><w:style w:type=\"paragraph\" w:styleId=\"A\"/><w:style w:type=\"paragraph\" w:styleId=\"A\"/></w:styles>"
        ),
    ] {
        assert!(Styles::from_xml(&styles).is_err());
    }
    let styles=Styles::from_xml(&format!("<w:styles xmlns:w=\"{W}\"><w:style w:type=\"paragraph\" w:styleId=\"A\"><w:basedOn w:val=\"B\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"B\"><w:basedOn w:val=\"A\"/></w:style></w:styles>")).unwrap();
    assert!(styles.chain(Some("A")).is_err());
}

#[test]
fn foreign_namespace_bidi_and_tab_elements_do_not_change_word_paragraph_semantics() {
    let xml = format!(
        "<w:p xmlns:w=\"{W}\" xmlns:f=\"urn:foreign\"><w:pPr><f:bidi/><w:tabs><f:tab w:val=\"end\" w:pos=\"999\"/><w:tab w:val=\"start\" w:pos=\"300\"/></w:tabs></w:pPr></w:p>"
    );
    let root = crate::document_format_sidecar::parse_xml(&xml).unwrap();
    let value = read(
        &root,
        &xml,
        &BTreeMap::new(),
        &Styles::default(),
        None,
        None,
    )
    .unwrap()
    .unwrap();
    assert_eq!(value["direction"], "ltr");
    assert_eq!(value["stops"].as_array().unwrap().len(), 1);
    assert_eq!(value["stops"][0]["positionTwips"], 300);
}

#[test]
fn resolved_duke_table_numbering_stops_remain_when_no_native_paragraph_value_replaces_them() {
    let xml = format!(
        "<w:p xmlns:w=\"{W}\"><w:pPr><w:tabs><w:tab w:val=\"end\" w:pos=\"900\"/></w:tabs></w:pPr></w:p>"
    );
    let root = crate::document_format_sidecar::parse_xml(&xml).unwrap();
    let fallback: Vec<duke_pages::ParagraphTabStop> = serde_json::from_value(
        json!([{"alignment":"left","positionTwips":300},{"alignment":"left","positionTwips":900}]),
    )
    .unwrap();
    let value = read(
        &root,
        &xml,
        &BTreeMap::new(),
        &Styles::default(),
        None,
        Some(&fallback),
    )
    .unwrap()
    .unwrap();
    assert_eq!(value["stops"][0]["positionTwips"], 300);
    assert_eq!(value["stops"][1]["alignment"], "end");
}

#[test]
fn clearing_every_inherited_stop_keeps_an_explicit_empty_typed_source() {
    let xml = format!(
        "<w:styles xmlns:w=\"{W}\"><w:docDefaults><w:pPrDefault><w:pPr><w:tabs><w:tab w:val=\"left\" w:pos=\"300\"/></w:tabs></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type=\"paragraph\" w:styleId=\"Base\"><w:pPr><w:tabs><w:tab w:val=\"right\" w:pos=\"900\"/></w:tabs></w:pPr></w:style><w:style w:type=\"paragraph\" w:styleId=\"Child\"><w:basedOn w:val=\"Base\"/><w:pPr><w:tabs><w:tab w:val=\"clear\" w:pos=\"300\"/></w:tabs></w:pPr></w:style></w:styles>"
    );
    let styles = Styles::from_xml(&xml).expect("valid inherited stop fixture");
    let value = parse(
        "<w:pPr><w:pStyle w:val=\"Child\"/><w:tabs><w:tab w:val=\"clear\" w:pos=\"900\"/></w:tabs></w:pPr>",
        &styles,
    );
    assert_eq!(
        value,
        json!({"version":1,"direction":"ltr","directionSpecified":false,"stops":[]})
    );
}

#[test]
fn a_clear_without_an_inherited_stop_remains_a_resolved_empty_grid() {
    let value = parse(
        "<w:pPr><w:tabs><w:tab w:val=\"clear\" w:pos=\"900\"/></w:tabs></w:pPr>",
        &Styles::default(),
    );
    assert_eq!(value["stops"], json!([]));
    assert_eq!(value["directionSpecified"], false);
}

#[test]
fn clearing_the_only_duke_fallback_stop_does_not_restore_a_legacy_cache() {
    let xml = format!(
        "<w:p xmlns:w=\"{W}\"><w:pPr><w:tabs><w:tab w:val=\"clear\" w:pos=\"300\"/></w:tabs></w:pPr></w:p>"
    );
    let root =
        crate::document_format_sidecar::parse_xml(&xml).expect("valid Word paragraph fixture");
    let fallback: Vec<duke_pages::ParagraphTabStop> =
        serde_json::from_value(json!([{"alignment":"left","positionTwips":300}]))
            .expect("valid Duke fallback stop");
    let value = read(
        &root,
        &xml,
        &BTreeMap::new(),
        &Styles::default(),
        None,
        Some(&fallback),
    )
    .expect("native tab source resolves")
    .expect("a clear retains a typed source");
    assert_eq!(
        value,
        json!({"version":1,"direction":"ltr","directionSpecified":false,"stops":[]})
    );
}

#[test]
fn a_later_active_stop_can_replace_the_same_position_after_a_clear() {
    let value = parse(
        "<w:pPr><w:tabs><w:tab w:val=\"left\" w:pos=\"900\"/><w:tab w:val=\"clear\" w:pos=\"900\"/><w:tab w:val=\"decimal\" w:leader=\"dot\" w:pos=\"900\"/></w:tabs></w:pPr>",
        &Styles::default(),
    );
    assert_eq!(
        value["stops"],
        json!([{"alignment":"decimal","leader":"dot","positionTwips":900}])
    );
}

#[test]
fn a_paragraph_without_tab_declarations_or_direction_still_has_no_typed_source() {
    for body in ["", "<w:pPr><w:tabs/></w:pPr>"] {
        let xml = format!("<w:p xmlns:w=\"{W}\">{body}<w:r><w:t>current text</w:t></w:r></w:p>");
        let root =
            crate::document_format_sidecar::parse_xml(&xml).expect("valid Word paragraph fixture");
        let value = read(
            &root,
            &xml,
            &BTreeMap::new(),
            &Styles::default(),
            None,
            None,
        )
        .expect("native tab source resolves");
        assert!(
            value.is_none(),
            "absence must remain distinguishable from a resolved empty grid"
        );
    }
}

#[test]
fn paragraph_settings_use_only_current_expanded_names_without_inventing_stops() {
    let source = format!(
        r#"<w:pPr xmlns:t="{}" xmlns:x="urn:foreign" t:defaultTabStop="0" x:fixedTabStops="1"><w:pPrChange><w:pPr t:fixedTabStops="1"/></w:pPrChange></w:pPr>"#,
        super::TAB_NS
    );
    let value = parse(&source, &Styles::default());
    assert_eq!(value["defaultTabStop"].as_f64(), Some(0.0));
    assert_eq!(value["stops"], json!([]));
    assert!(value.get("fixedTabStops").is_none());
    for invalid in ["NaN", "-2", "inf", "oops"] {
        let source = format!(
            r#"<w:pPr xmlns:t="{}" t:defaultTabStop="{invalid}" t:fixedTabStops="0"><w:bidi/></w:pPr>"#,
            super::TAB_NS
        );
        let value = parse(&source, &Styles::default());
        assert!(value.get("defaultTabStop").is_none());
        assert_eq!(value["fixedTabStops"], 0);
        assert_eq!(value["direction"], "rtl");
    }
}

#[test]
fn story_settings_follow_the_enclosing_prefix_and_do_not_leak_to_siblings() {
    let xml = format!(
        r#"<w:hdr xmlns:w="{W}" xmlns:t="{}"><w:p><w:pPr t:fixedTabStops="1" t:defaultTabStop="6.25"/><w:r><w:tab/></w:r></w:p><w:p><w:pPr xmlns:t="urn:foreign" t:defaultTabStop="4"/></w:p></w:hdr>"#,
        super::TAB_NS
    );
    let story = crate::story_fields::parse_story(&xml).unwrap();
    assert_eq!(
        story.paragraphs[0].office_paragraph_tabs,
        Some(json!({"version":1,"fixedTabStops":1,"defaultTabStop":6.25}))
    );
    assert!(story.paragraphs[1].office_paragraph_tabs.is_none());
}
