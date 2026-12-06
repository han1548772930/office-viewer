//! Deferred native paragraph/style-chain source contracts.
use std::collections::BTreeMap;
use serde_json::json;
use super::{Styles,read};

const W:&str="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
fn parse(body:&str,styles:&Styles)->serde_json::Value{
    let xml=format!("<w:p xmlns:w=\"{W}\">{body}<w:r><w:t>current text</w:t></w:r></w:p>");
    let root=crate::document_format_sidecar::parse_xml(&xml).unwrap();read(&root,&xml,&BTreeMap::new(),styles,None,None).unwrap().unwrap()
}

#[test]
fn actual_start_end_and_unknown_leaders_do_not_become_a_fabricated_left_stop(){
    let value=parse("<w:pPr><w:tabs><w:tab w:val=\"start\" w:pos=\"300\"/><w:tab w:val=\"end\" w:leader=\"heavy\" w:pos=\"900\"/></w:tabs></w:pPr>",&Styles::default());
    assert_eq!(value["direction"],"ltr");assert_eq!(value["stops"][0]["alignment"],"start");assert_eq!(value["stops"][1]["alignment"],"end");assert_eq!(value["stops"][1]["leader"],"heavy");
    assert!(!value.to_string().contains("current text"));
}

#[test]
fn inherited_bidi_and_tabs_resolve_through_defaults_based_on_and_current_direct_clears(){
    let xml=format!("<w:styles xmlns:w=\"{W}\"><w:docDefaults><w:pPrDefault><w:pPr><w:bidi/><w:tabs><w:tab w:val=\"start\" w:pos=\"300\"/></w:tabs></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type=\"paragraph\" w:styleId=\"Base\"><w:pPr><w:tabs><w:tab w:val=\"end\" w:pos=\"900\"/></w:tabs></w:pPr></w:style><w:style w:type=\"paragraph\" w:styleId=\"Child\"><w:basedOn w:val=\"Base\"/><w:pPr><w:tabs><w:tab w:val=\"center\" w:pos=\"1200\"/></w:tabs></w:pPr></w:style></w:styles>");
    let styles=Styles::from_xml(&xml).unwrap();let value=parse("<w:pPr><w:pStyle w:val=\"Child\"/><w:bidi w:val=\"0\"/><w:tabs><w:tab w:val=\"clear\" w:pos=\"300\"/><w:tab w:val=\"start\" w:pos=\"1500\"/></w:tabs></w:pPr>",&styles);
    assert_eq!(value["direction"],"ltr");assert_eq!(value["stops"].as_array().unwrap().iter().map(|stop|stop["positionTwips"].as_i64().unwrap()).collect::<Vec<_>>(),vec![900,1200,1500]);assert_eq!(value["stops"][0]["alignment"],"end");
}

#[test]
fn the_real_default_paragraph_style_supplies_direction_without_guessing_from_run_language(){
    let styles=Styles::from_xml(&format!("<w:styles xmlns:w=\"{W}\"><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"BodyRTL\"><w:pPr><w:bidi/><w:tabs><w:tab w:val=\"end\" w:pos=\"900\"/></w:tabs></w:pPr></w:style></w:styles>")).unwrap();
    assert_eq!(parse("",&styles)["direction"],"rtl");assert_eq!(parse("<w:pPr><w:bidi w:val=\"false\"/></w:pPr>",&styles)["direction"],"ltr");
}

#[test]
fn cyclic_duplicate_and_invalid_native_style_values_are_explicit_errors(){
    for styles in [format!("<w:styles xmlns:w=\"{W}\"><w:style w:type=\"paragraph\" w:styleId=\"A\"><w:pPr><w:bidi w:val=\"maybe\"/></w:pPr></w:style></w:styles>"),
        format!("<w:styles xmlns:w=\"{W}\"><w:style w:type=\"paragraph\" w:styleId=\"A\"/><w:style w:type=\"paragraph\" w:styleId=\"A\"/></w:styles>")]{assert!(Styles::from_xml(&styles).is_err());}
    let styles=Styles::from_xml(&format!("<w:styles xmlns:w=\"{W}\"><w:style w:type=\"paragraph\" w:styleId=\"A\"><w:basedOn w:val=\"B\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"B\"><w:basedOn w:val=\"A\"/></w:style></w:styles>")).unwrap();assert!(styles.chain(Some("A")).is_err());
}

#[test]
fn foreign_namespace_bidi_and_tab_elements_do_not_change_word_paragraph_semantics(){
    let xml=format!("<w:p xmlns:w=\"{W}\" xmlns:f=\"urn:foreign\"><w:pPr><f:bidi/><w:tabs><f:tab w:val=\"end\" w:pos=\"999\"/><w:tab w:val=\"start\" w:pos=\"300\"/></w:tabs></w:pPr></w:p>");
    let root=crate::document_format_sidecar::parse_xml(&xml).unwrap();let value=read(&root,&xml,&BTreeMap::new(),&Styles::default(),None,None).unwrap().unwrap();assert_eq!(value["direction"],"ltr");assert_eq!(value["stops"].as_array().unwrap().len(),1);assert_eq!(value["stops"][0]["positionTwips"],300);
}

#[test]
fn resolved_duke_table_numbering_stops_remain_when_no_native_paragraph_value_replaces_them(){
    let xml=format!("<w:p xmlns:w=\"{W}\"><w:pPr><w:tabs><w:tab w:val=\"end\" w:pos=\"900\"/></w:tabs></w:pPr></w:p>");let root=crate::document_format_sidecar::parse_xml(&xml).unwrap();
    let fallback:Vec<duke_pages::ParagraphTabStop>=serde_json::from_value(json!([{"alignment":"left","positionTwips":300},{"alignment":"left","positionTwips":900}])).unwrap();
    let value=read(&root,&xml,&BTreeMap::new(),&Styles::default(),None,Some(&fallback)).unwrap().unwrap();assert_eq!(value["stops"][0]["positionTwips"],300);assert_eq!(value["stops"][1]["alignment"],"end");
}
