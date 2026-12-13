//! Deferred real writer -> native ZIP -> Duke-backed parser contracts.
//! Editing ZIP XML simulates an external application's edits; it is not Word acceptance.
use std::io::{Cursor, Read, Write};

use serde_json::{Value, json};
use zip::{ZipArchive, ZipWriter, write::SimpleFileOptions};

#[path = "document_structure_property_roundtrip_tests.rs"]
mod property_roundtrip_tests;

fn paragraph(id:&str,text:&str)->Value{json!({"id":id,"type":"paragraph","level":0,"runs":[{"text":text}],"style":{},"metadata":{}})}
fn container(kind:&str,id:&str)->Value{
    let mut value=json!({"id":id,"type":kind,"level":0,"runs":[],"style":{},"metadata":{},"children":[paragraph(&format!("{id}-p"),&format!("{id} current text"))]});
    if kind=="callout"{value["callout"]=json!({"icon":"💡","showIcon":true,"backgroundColor":"#eef6ff","borderColor":"#a8c7e8","borderWidth":1,"borderOpacity":1,"borderStyle":"solid","borderRadius":6,"paddingTop":12,"paddingRight":12,"paddingBottom":12,"paddingLeft":12,"iconSize":18,"iconGap":10});}
    if kind=="code"{value["code"]=json!({"language":"rust","showLineNumbers":true,"tabSize":4,"wrap":false});}
    value
}
fn model()->Value{
    let columns=json!({"id":"columns","type":"columns","level":0,"runs":[],"style":{},"metadata":{},"columns":{"version":1,"gap":20,"layout":"fixed","responsive":"shrink","columns":[
      {"id":"left","widthRatio":1,"blocks":[paragraph("left-p","Left current text")]},{"id":"right","widthRatio":1,"blocks":[paragraph("right-p","Right current text")]}]}});
    json!({"kind":"document","blocks":[columns,container("quote","quote"),container("callout","callout"),container("code","code")]})
}
fn export(model:&Value)->Vec<u8>{office_writer::export_docx_bytes(&model.to_string()).unwrap().0}
fn reopen(bytes:&[u8])->Value{serde_json::to_value(crate::parser::parse_office_bytes(bytes,"native-structures.docx").unwrap()).unwrap()["payload"]["data"].clone()}
fn controls(data:&Value)->Vec<&Value>{data["nativeContentControls"].as_array().unwrap().iter().filter(|control|control["properties"]["tag"].as_str().is_some_and(|tag|tag.starts_with("office-structure:v1:"))).collect()}
fn edit(bytes:&[u8],target:&str,change:impl FnOnce(String)->String)->Vec<u8>{
    let mut archive=ZipArchive::new(Cursor::new(bytes)).unwrap();let mut result=ZipWriter::new(Cursor::new(Vec::new()));let mut change=Some(change);
    for index in 0..archive.len(){let mut file=archive.by_index(index).unwrap();let name=file.name().expect("the ZIP entry has a valid name").into_owned();let mut data=Vec::new();file.read_to_end(&mut data).unwrap();
        if name==target{data=change.take().unwrap()(String::from_utf8(data).unwrap()).into_bytes();}
        result.start_file(name,SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated)).unwrap();result.write_all(&data).unwrap();
    }
    assert!(change.is_none(),"the simulated Office edit must change a real package part");result.finish().unwrap().into_inner()
}

fn measured_tab_model()->Value{
    let text="current\ttab text";let mut hash=2166136261u32;
    for unit in text.encode_utf16(){hash=(hash^u32::from(unit)).wrapping_mul(16777619);}
    let mut block=container("code","measured-code");block["code"]["showLineNumbers"]=json!(false);
    block["children"][0]=json!({"id":"measured-p","type":"paragraph","level":0,"runs":[{"text":text,"fontFamily":"Arial","fontSize":18}],"style":{},"metadata":{}});
    json!({"kind":"document","blocks":[block],"metadata":{"source":{"defaultTabStopTwips":450},"officeCodeTabMetrics":{
      "version":1,"source":{"kind":"native","id":"roundtrip-font-fixture"},"entries":[{"paragraphId":"measured-p","tabSize":4,
      "font":{"family":"Arial","sizePt":18,"bold":false,"italic":false,"verticalAlign":"baseline"},"advancePx":24.0,"extentPx":240.0,
      "textHash":format!("{hash:08x}"),"textLength":text.encode_utf16().count(),"runFonts":[{"family":"Arial","sizePt":18,"bold":false,"italic":false,"verticalAlign":"baseline","textLength":text.encode_utf16().count()}]}]}}})
}

#[test]
fn measured_code_tab_positions_and_document_default_reopen_through_the_real_parser(){
    let data=reopen(&export(&measured_tab_model()));let serialized=data["blocks"].to_string();
    assert_eq!(data["defaultTabStopTwips"],450);assert!(serialized.contains("\"positionTwips\":360"));assert!(serialized.contains("\"positionTwips\":3600"));
    assert!(serialized.contains("Arial")&&serialized.contains("\\t"));
    assert!(!data["nativeContentControls"].to_string().contains("officeCodeTabMetrics"));
}

#[test]
fn external_tab_and_font_edits_reopen_as_current_paragraph_data(){
    let bytes=edit(&export(&measured_tab_model()),"word/document.xml",|xml|xml.replace("w:pos=\"360\"","w:pos=\"555\"").replace("w:ascii=\"Arial\"","w:ascii=\"Courier New\""));
    let data=reopen(&bytes);let serialized=data["blocks"].to_string();
    assert!(serialized.contains("\"positionTwips\":555"));assert!(serialized.contains("Courier New"));assert!(serialized.contains("current"));
    assert_eq!(controls(&data).len(),1);
}

#[test]
fn a_non_default_native_tab_interval_is_preserved_when_only_settings_are_edited(){
    let bytes=edit(&export(&measured_tab_model()),"word/settings.xml",|xml|xml.replace("w:defaultTabStop w:val=\"450\"","w:defaultTabStop w:val=\"900\""));
    let data=reopen(&bytes);assert_eq!(data["defaultTabStopTwips"],900);assert!(data["blocks"].to_string().contains("\"positionTwips\":360"));
}

#[test]
fn native_decimal_and_bar_values_reopen_in_typed_stops_and_complete_current_paragraph_source(){
    for alignment in ["decimal","bar"]{
        let bytes=edit(&export(&measured_tab_model()),"word/document.xml",|xml|{assert!(xml.contains("w:val=\"left\" w:pos=\"360\""));xml.replacen("w:val=\"left\" w:pos=\"360\"",&format!("w:val=\"{alignment}\" w:pos=\"360\""),1)});
        let data=reopen(&bytes);let serialized=data["blocks"].to_string();
        assert!(serialized.contains(&format!("\"alignment\":\"{alignment}\"")),"{alignment}");
        assert!(serialized.contains(&format!("w:val=\\\"{alignment}\\\"")),"the original native pPr must remain current source");
        assert!(serialized.contains("current")&&serialized.contains("\\t"));assert_eq!(controls(&data).len(),1);
    }
}

#[test]
fn raw_start_end_and_bidi_reopen_without_being_replaced_by_the_duke_left_enum(){
    for alignment in ["start","end"]{
        let bytes=edit(&export(&measured_tab_model()),"word/document.xml",|xml|xml.replacen("w:val=\"left\" w:pos=\"360\"",&format!("w:val=\"{alignment}\" w:pos=\"360\""),1).replacen("</w:tabs>","</w:tabs><w:bidi/>",1));
        let data=reopen(&bytes);let serialized=data["blocks"].to_string();
        assert!(serialized.contains("\"officeParagraphTabs\""));assert!(serialized.contains("\"direction\":\"rtl\""));assert!(serialized.contains(&format!("\"alignment\":\"{alignment}\"")));
        assert!(serialized.contains("current")&&serialized.contains("\\t"));
    }
}

#[test]
fn default_style_bidi_and_logical_stops_are_resolved_from_the_actual_package_style_chain(){
    let bytes=edit(&export(&measured_tab_model()),"word/styles.xml",|xml|xml.replace("<w:name w:val=\"Normal\"/><w:qFormat/>","<w:name w:val=\"Normal\"/><w:qFormat/><w:pPr><w:tabs><w:tab w:val=\"end\" w:pos=\"999\"/></w:tabs><w:bidi/></w:pPr>"));
    let data=reopen(&bytes);let serialized=data["blocks"].to_string();
    assert!(serialized.contains("\"direction\":\"rtl\""));assert!(serialized.contains("\"alignment\":\"end\""));assert!(serialized.contains("\"positionTwips\":999"));
    assert!(serialized.contains("current"));assert_eq!(controls(&data).len(),1);
}

#[test]
fn a_single_native_decimal_cell_without_a_tab_reopens_without_inventing_a_logical_character(){
    let bytes=edit(&export(&measured_tab_model()),"word/document.xml",|xml|{
        let start=xml.find("<w:tabs").unwrap();let end=start+xml[start..].find("</w:tabs>").unwrap()+"</w:tabs>".len();
        format!("{}<w:tabs><w:tab w:val=\"decimal\" w:pos=\"1800\"/></w:tabs>{}",&xml[..start],&xml[end..]).replace("<w:tab/>","").replace("current","123.45 ").replace("tab text","kg")
    });
    let data=reopen(&bytes);let serialized=data["blocks"].to_string();
    assert!(serialized.contains("123.45 ")&&serialized.contains("kg"));assert!(!serialized.contains("\\t"));
    assert!(serialized.contains("\"alignment\":\"decimal\"")&&serialized.contains("\"positionTwips\":1800"));
    assert_eq!(controls(&data).len(),1);
}

#[test]
fn real_native_table_sdt_boundaries_reopen_with_current_physical_ranges_and_no_saved_child_body(){
    let data=reopen(&export(&model()));let controls=controls(&data);assert_eq!(controls.len(),4);
    for control in controls{assert_eq!(control["blockIds"].as_array().unwrap().len(),1);assert!(!control["textRanges"].as_array().unwrap().is_empty());
        let source=&control["properties"]["metadata"]["officeStructure"];assert_eq!(source["version"],1);assert!(source["block"].get("children").is_none());assert!(source["block"].get("runs").is_none());}
    let text=data["blocks"].to_string();for expected in ["Left current text","Right current text","quote current text","callout current text","code current text"]{assert!(text.contains(expected),"{expected}");}
}

#[test]
fn external_native_text_edits_keep_the_property_descriptor_but_read_the_new_native_text(){
    let bytes=edit(&export(&model()),"word/document.xml",|xml|xml.replace("quote current text","Externally edited quote 😀").replace("code current text","Externally edited code"));
    let data=reopen(&bytes);let text=data["blocks"].to_string();assert!(text.contains("Externally edited quote 😀"));assert!(text.contains("Externally edited code"));assert!(!text.contains("quote current text"));
    assert_eq!(controls(&data).iter().filter(|control|control["properties"]["metadata"]["officeStructure"]["version"]==1).count(),4);
}

#[test]
fn external_alias_or_unknown_sdt_property_edits_invalidate_old_author_properties(){
    for replacement in ["<w:alias w:val=\"External alias\"/>","<f:flag xmlns:f=\"urn:future\" f:hint=\"external\"/>"]{
        let bytes=edit(&export(&model()),"word/document.xml",|xml|xml.replacen("</w:sdtPr>",&format!("{replacement}</w:sdtPr>"),1));
        let data=reopen(&bytes);let controls=controls(&data);assert_eq!(controls.len(),4);
        assert_eq!(controls.iter().filter(|control|control["properties"]["metadata"]["officeStructure"].is_null()).count(),1);
        assert!(data["blocks"].to_string().contains("Left current text"));assert!(controls.iter().any(|control|control["properties"]["rawSdtPr"].as_str().is_some_and(|xml|xml.contains("External alias")||xml.contains("external"))));
    }
}

#[test]
fn external_cell_width_and_text_edits_keep_actual_native_table_geometry_and_current_children(){
    let bytes=edit(&export(&model()),"word/document.xml",|xml|xml.replacen("w:w=\"4875\"","w:w=\"4500\"",1).replace("Left current text","Changed left"));
    let data=reopen(&bytes);assert!(data["blocks"].to_string().contains("Changed left"));
    let serialized=data["blocks"].to_string();assert!(serialized.contains("4500"));
    assert!(controls(&data).iter().all(|control|control["properties"]["metadata"]["officeStructure"]["version"]==1));
}

#[test]
fn header_footer_structure_sources_are_current_real_story_ranges_and_nested_user_controls_survive(){
    let mut model=json!({"kind":"document","blocks":[paragraph("body","Body")],"sectionHeaderFooters":{"first":{"header":"","footer":"","storyContent":{
      "header":{"runs":[],"paragraphs":[],"blocks":[container("quote","header-quote")]},
      "footer":{"runs":[],"paragraphs":[],"blocks":[container("code","footer-code")]}}}},
      "contentControls":[{"id":"user","type":"richText","placement":"inline","blockId":"header-quote-p","startOffset":0,"endOffset":6,"alias":"User alias","tag":"user-tag","lock":"sdtLocked"}]});
    model["sectionHeaderFooters"]["first"]["storyContent"]["header"]["blocks"][0]["children"][0]["metadata"]["headingCollapsed"]=json!(false);
    let bytes=edit(&export(&model),"word/header1.xml",|xml|xml.replace("quote current text","quote external text"));let data=reopen(&bytes);
    let sources=controls(&data);assert_eq!(sources.len(),2);assert!(sources.iter().any(|control|control["story"]=="header"&&control["partName"]=="word/header1.xml"));
    assert!(sources.iter().any(|control|control["story"]=="footer"&&control["partName"]=="word/footer2.xml"));
    let user=data["nativeContentControls"].as_array().unwrap().iter().find(|control|control["id"]=="user").unwrap();assert_eq!(user["properties"]["alias"],"User alias");assert_eq!(user["properties"]["lock"],"sdtLocked");assert!(user["parentId"].is_string());
}

#[test]
fn actual_native_section_pages_margins_and_columns_reopen_as_current_geometry_dtos(){
    let input=json!({"kind":"document","page":{"width":800,"height":1000,"marginTop":40,"marginBottom":40,"marginLeft":50,"marginRight":50},
      "sectionSetup":{"columnCount":2,"columnGap":20,"columnSeparator":"line"},"blocks":[container("quote","first"),
      {"id":"next","type":"sectionBreak","sectionBreak":{"type":"nextPage","setup":{"width":600,"marginLeft":0,"marginRight":0,"columnCount":1}},"runs":[]},container("quote","second")]});
    let data=reopen(&export(&input));let sections=data["sectionLayout"].as_array().unwrap();assert_eq!(sections.len(),2);
    assert_eq!(sections[0]["geometry"]["width"],800.0);assert_eq!(sections[0]["geometry"]["columnCount"],2);assert_eq!(sections[0]["geometry"]["columnGap"],20.0);
    assert_eq!(sections[1]["geometry"]["width"],600.0);assert_eq!(sections[1]["geometry"]["marginLeft"],0.0);assert_eq!(sections[1]["geometry"]["columnCount"],1);
}

#[test]
fn native_responsive_stack_reopens_with_all_current_physical_rows_and_the_property_only_mode_descriptor(){
    let mut input=model();input["blocks"].as_array_mut().unwrap().truncate(1);input["page"]=json!({"width":300,"height":700,"marginTop":30,"marginBottom":30,"marginLeft":50,"marginRight":50});
    input["blocks"][0]["columns"]["responsive"]=json!("stack");for column in input["blocks"][0]["columns"]["columns"].as_array_mut().unwrap(){column["minWidth"]=json!(150);}
    let bytes=edit(&export(&input),"word/document.xml",|xml|xml.replace("Right current text","Stacked right edited outside"));let data=reopen(&bytes);let controls=controls(&data);
    assert_eq!(controls.len(),1);let source=&controls[0]["properties"]["metadata"]["officeStructure"];assert_eq!(source["presentation"]["mode"],"stacked");assert_eq!(source["presentation"]["hostWidth"],200.0);
    assert_eq!(controls[0]["blockIds"].as_array().unwrap().len(),1);assert_eq!(source["block"]["columns"]["columns"].as_array().unwrap().len(),2);
    let serialized=data["blocks"].to_string();assert!(serialized.contains("Stacked right edited outside"));assert!(serialized.contains("Left current text"));
    assert_eq!(data["sectionLayout"][0]["geometry"]["width"],300.0);
}

#[test]
fn native_unequal_section_columns_reopen_current_widths_spacing_and_unknown_properties(){
    let mut input=model();input["page"]=json!({"width":600,"height":800,"marginLeft":50,"marginRight":50,"marginTop":40,"marginBottom":40});
    input["sectionSetup"]=json!({"columnProperties":[{"width":120,"paddingEnd":20},{"width":350,"paddingEnd":7}],"columnSource":{"version":1,
      "xml":"<w:cols xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:f=\"urn:future\" f:flag=\"keep\"/>"}});
    let data=reopen(&export(&input));let geometry=&data["sectionLayout"][0]["geometry"];
    assert_eq!(geometry["columnCount"],2);assert_eq!(geometry["columnProperties"],json!([{"width":120.0,"paddingEnd":20.0},{"width":350.0,"paddingEnd":7.0}]));
    assert!(geometry["unsupportedFeatures"].as_array().is_none_or(Vec::is_empty));assert!(geometry["columnSource"]["xml"].as_str().unwrap().contains("keep"));
}

#[test]
fn real_native_fit_metadata_preserves_requested_columns_until_an_external_column_or_host_edit(){
    let mut input=model();input["page"]=json!({"width":600,"height":800,"marginLeft":50,"marginRight":50,"marginTop":40,"marginBottom":40});
    input["sectionSetup"]=json!({"columnProperties":[{"width":400,"paddingEnd":40},{"width":600,"paddingEnd":10}]});let bytes=export(&input);
    let parsed = reopen(&bytes);
    for (actual, expected) in parsed["sectionLayout"][0]["geometry"]["columnProperties"].as_array().unwrap().iter().zip(input["sectionSetup"]["columnProperties"].as_array().unwrap()) {
        for property in ["width", "paddingEnd"] { assert_eq!(actual[property].as_f64(), expected[property].as_f64()); }
    }
    for change_column in [true,false]{let changed=edit(&bytes,"word/document.xml",|xml|if change_column{xml.replace("<w:col w:w=\"3000\"","<w:col w:w=\"3150\"")}else{xml.replace("w:left=\"750\"","w:left=\"900\"")});
        let data=reopen(&changed);let columns=&data["sectionLayout"][0]["geometry"]["columnProperties"];assert_eq!(columns[1]["width"],300.0);assert_eq!(columns[0]["width"],if change_column{210.0}else{200.0});
    }
}

#[test]
fn native_equal_columns_with_omitted_gap_reopen_the_official_720_twip_default(){
    let mut input=model();input["sectionSetup"]=json!({"columnCount":2,"columnGap":20});
    let bytes=edit(&export(&input),"word/document.xml",|xml|xml.replace("w:space=\"300\"",""));let data=reopen(&bytes);
    assert_eq!(data["sectionLayout"][0]["geometry"]["columnGap"],48.0);assert!(data["sectionLayout"][0]["geometry"].get("columnProperties").is_none());
}

#[test]
fn legacy_geometry_flags_migrate_the_owned_export_candidate_and_reopen_actual_native_unequal_columns(){
    let xml="<w:sectPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:cols w:equalWidth=\"0\"><w:col w:w=\"1500\"/><w:col w:w=\"4500\"/></w:cols></w:sectPr>";
    let input=json!({"kind":"document","blocks":[paragraph("body","Current text")],"sectionSetup":{"columnCount":2},"metadata":{"source":{"sectionLayout":[{
      "sectionPropertiesXml":xml,"geometry":{"version":1,"columnCount":2,"unsupportedFeatures":["explicitSectionColumnWidths","implicitSectionColumnGap"]}}]}}});
    let before=input.clone();let data=reopen(&export(&input));assert_eq!(input,before);
    assert_eq!(data["sectionLayout"][0]["geometry"]["columnProperties"],json!([{"width":100.0,"paddingEnd":0.0},{"width":300.0,"paddingEnd":0.0}]));
    assert!(data["sectionLayout"][0]["geometry"].get("unsupportedFeatures").is_none());
}

#[test]
fn a_legacy_snapshot_with_conflicting_authored_geometry_is_rejected_before_real_docx_export(){
    let input=json!({"kind":"document","blocks":[paragraph("body","Current text")],"sectionSetup":{"columnCount":2,"columnGap":18},"metadata":{"source":{"sectionLayout":[{
      "sectionPropertiesXml":"<w:sectPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:cols w:num=\"2\"/></w:sectPr>",
      "geometry":{"version":1,"columnCount":2,"unsupportedFeatures":["implicitSectionColumnGap"]}}]}}});
    assert!(office_writer::export_docx_bytes(&input.to_string()).is_err());
}

#[test]
fn multiline_implicit_code_reopens_actual_native_text_breaks_and_one_decimal_stop(){
    for line_break in ["\n","\u{2028}"]{
        let mut block=container("code","implicit-code");block["children"][0]["runs"][0]["text"]=json!(format!("123.45 kg{line_break}67.89 kg"));
        block["children"][0]["metadata"]=json!({"source":{"details":{"style":{"tabStops":[{"alignment":"decimal","positionTwips":1800}]},"sourceFormat":{
          "version":1,"propertiesXml":"<w:pPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:tabs><w:tab w:val=\"decimal\" w:pos=\"1800\"/></w:tabs></w:pPr>"}}},
          "officeCodeTabSource":{"version":1,"tabSize":4,"font":{"family":"Consolas","sizePt":10,"bold":false,"italic":false,"verticalAlign":"baseline"},"stops":[{"alignment":"decimal","positionTwips":1800}],"defaultStopTwips":720}});
        let input=json!({"kind":"document","blocks":[block]});let before=input.clone();let data=reopen(&export(&input));assert_eq!(input,before);
        let serialized=data["blocks"].to_string();assert!(serialized.contains("123.45 kg")&&serialized.contains("67.89 kg")&&serialized.contains("\\n"));
        assert!(serialized.contains("\"alignment\":\"decimal\"")&&serialized.contains("\"positionTwips\":1800"));
        fn visible(blocks:&Value)->Vec<&str>{blocks.as_array().into_iter().flatten().flat_map(|block|{
            let mut text=Vec::new();if block["details"]["kind"]=="paragraph"{if let Some(content)=block["content"].as_str(){text.push(content);}}
            text.extend(visible(&block["children"]));text
        }).collect()}
        let actual=visible(&data["blocks"]);assert!(actual.iter().any(|text|text.contains("123.45 kg\n67.89 kg")));assert!(actual.iter().all(|text|!text.contains('\t')));
        let sources=controls(&data);assert_eq!(sources.len(),1);assert_eq!(sources[0]["properties"]["metadata"]["officeStructure"]["block"]["code"]["wrap"],false);
    }
}

#[test]
fn externally_edited_multiline_decimal_source_reopens_current_text_and_current_native_position(){
    let mut input=measured_tab_model();input["blocks"][0]["code"]["wrap"]=json!(true);
    // The text edit happens in the actual package after author metadata and
    // measured grids have been produced, so reopening must trust native text.
    let bytes=edit(&export(&input),"word/document.xml",|xml|{
        let start=xml.find("<w:tabs>").unwrap();let end=start+xml[start..].find("</w:tabs>").unwrap()+"</w:tabs>".len();
        let xml=format!("{}<w:tabs><w:tab w:val=\"decimal\" w:pos=\"2100\"/></w:tabs>{}",&xml[..start],&xml[end..]);
        xml.replace("current", "123.45 kg").replace("<w:tab/>","<w:br/>").replace("tab text","67.89 kg")
    });
    let data=reopen(&bytes);let serialized=data["blocks"].to_string();
    assert!(serialized.contains("123.45 kg")&&serialized.contains("67.89 kg")&&serialized.contains("\\n"));
    assert!(serialized.contains("\"positionTwips\":2100")&&serialized.contains("\"alignment\":\"decimal\""));
    assert!(!serialized.contains("\\t"));assert_eq!(controls(&data).len(),1);
}

fn native_header_code_field_model(instruction:&str)->Value{
    let mut block=container("code","header-field-code");block["code"]["showLineNumbers"]=json!(false);
    block["children"][0]["runs"]=json!([{"text":"8888.50 kg","fontFamily":"Consolas","fontSize":10}]);
    block["children"][0]["metadata"]=json!({"documentTextFields":{"version":1,"fields":[{"id":"header-page","field":"PAGE","instruction":instruction,"cachedResult":"stale","startOffset":0,"endOffset":4}]},
      "source":{"details":{"style":{"tabStops":[{"alignment":"decimal","positionTwips":1800}]},"sourceFormat":{"version":1,
      "propertiesXml":"<w:pPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:tabs><w:tab w:val=\"decimal\" w:pos=\"1800\"/></w:tabs></w:pPr>"}}},
      "officeCodeTabSource":{"version":1,"tabSize":4,"font":{"family":"Consolas","sizePt":10,"bold":false,"italic":false,"verticalAlign":"baseline"},"stops":[{"alignment":"decimal","positionTwips":1800}],"defaultStopTwips":720}});
    json!({"kind":"document","blocks":[paragraph("body","Body")],"sectionSetup":{"pageNumberStart":16},"sectionHeaderFooters":{"first":{"header":"","footer":"","storyContent":{
      "header":{"runs":[],"paragraphs":[],"blocks":[block]}}}}})
}

#[test]
fn native_header_code_keeps_numeric_instructions_current_result_text_and_decimal_properties_on_reopen(){
    for instruction in ["PAGE \\*ROMAN","PAGE \\*ArabicDash","PAGE \\# \"0.00\""]{
        let input=native_header_code_field_model(instruction);let before=input.clone();let data=reopen(&export(&input));assert_eq!(input,before);
        let story=&data["sectionLayout"][0]["headerSections"][0]["storyText"];
        let field=&story["fields"][0];assert_eq!(field["field"],"PAGE");assert_eq!(field["instruction"],instruction);assert_eq!(field["cachedResult"],"8888");
        let source=story["sourceXml"].as_str().unwrap();assert!(source.contains("w:val=\"decimal\"")&&source.contains("w:pos=\"1800\""));
        assert!(!source.contains("<w:tab/>"));assert!(controls(&data).iter().any(|control|control["story"]=="header"));
    }
}

#[test]
fn external_header_code_field_instruction_cache_and_stop_edits_override_old_author_metadata(){
    let bytes=edit(&export(&native_header_code_field_model("PAGE \\*ROMAN")),"word/header1.xml",|xml|
      xml.replace("8888","27").replace("PAGE \\*ROMAN","PAGE \\*alphabetic").replace("w:pos=\"1800\"","w:pos=\"2100\""));
    let data=reopen(&bytes);let story=&data["sectionLayout"][0]["headerSections"][0]["storyText"];let field=&story["fields"][0];
    assert_eq!(field["instruction"],"PAGE \\*alphabetic");assert_eq!(field["cachedResult"],"27");assert!(story["sourceXml"].as_str().unwrap().contains("w:pos=\"2100\""));
    assert!(controls(&data).iter().any(|control|control["story"]=="header"&&control["partName"]=="word/header1.xml"));
}

#[test]
fn actual_flat_header_native_field_locks_and_cached_results_reopen_without_recomputation(){
    let input=json!({"kind":"document","blocks":[paragraph("body","Body")],"sectionSetup":{"pageNumberStart":19},"sectionHeaderFooters":{"first":{
      "header":" / ","footer":"","pageFields":[{"story":"header","field":"PAGE","instruction":"PAGE \\*ROMAN","offset":0,"cachedResult":"19","locked":true},
      {"story":"header","field":"NUMPAGES","instruction":"NUMPAGES","offset":3,"cachedResult":"88","locked":true}]}}});
    let before=input.clone();let data=reopen(&export(&input));assert_eq!(input,before);
    let story=&data["sectionLayout"][0]["headerSections"][0]["storyText"];let fields=story["fields"].as_array().unwrap();assert_eq!(fields.len(),2);
    assert!(fields.iter().all(|field|field["locked"]==true));assert_eq!(fields[0]["cachedResult"],"19");assert_eq!(fields[1]["cachedResult"],"88");
    assert!(story["sourceXml"].as_str().unwrap().contains("w:fldLock=\"true\""));
}

#[test]
fn externally_unlocked_flat_header_fields_reopen_current_flags_and_keep_actual_cache_text(){
    let input=json!({"kind":"document","blocks":[paragraph("body","Body")],"sectionHeaderFooters":{"first":{"header":"","footer":"","pageFields":[{
      "story":"header","field":"PAGE","instruction":"PAGE","offset":0,"cachedResult":"19","locked":true}]}}});
    let bytes=edit(&export(&input),"word/header1.xml",|xml|{assert!(xml.contains("w:fldLock=\"true\""));xml.replace("w:fldLock=\"true\"","w:fldLock=\"false\"")});
    let data=reopen(&bytes);let field=&data["sectionLayout"][0]["headerSections"][0]["storyText"]["fields"][0];
    assert_eq!(field["locked"],false);assert_eq!(field["cachedResult"],"19");assert_eq!(field["instruction"],"PAGE");
}

fn object_column_source_model()->Value{
    let mut input=model();input["page"]=json!({"width":360,"height":700,"marginLeft":30,"marginRight":30,"marginTop":30,"marginBottom":30});
    input["sectionSetup"]=json!({"columnProperties":[{"width":80,"paddingEnd":20},{"width":200,"paddingEnd":0}]});
    input["blocks"].as_array_mut().unwrap().insert(0,json!({"id":"flow-image","type":"image","runs":[],"style":{},"metadata":{"image":{
      "src":"data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/J5sAAAAASUVORK5CYII=","alt":"Flow image","width":60,"height":40,"wrappingStyle":"inline"}}}));
    input["blocks"].as_array_mut().unwrap().extend([json!({"id":"next","type":"sectionBreak","runs":[],"sectionBreak":{"type":"continuous","setup":{"columnCount":1,"columnGap":0}}}),paragraph("after","Following section")]);
    input
}

#[test]
fn native_continuous_columns_keep_real_images_tables_and_editable_column_group_sources(){
    let input=object_column_source_model();let before=input.clone();let data=reopen(&export(&input));assert_eq!(input,before);
    assert_eq!(data["sectionLayout"][0]["geometry"]["columnProperties"],json!([{"width":80.0,"paddingEnd":20.0},{"width":200.0,"paddingEnd":0.0}]));
    assert_eq!(data["sectionLayout"][1]["geometry"]["columnCount"],1);
    let text=data["blocks"].to_string();assert!(text.contains("Flow image")&&text.contains("Left current text")&&text.contains("Following section"));
    assert!(controls(&data).iter().any(|control|control["properties"]["metadata"]["officeStructure"]["kind"]=="columns"));
    assert!(data["blocks"].to_string().contains("\"type\":\"table\""));
}

#[test]
fn externally_edited_object_and_column_cell_content_reopen_current_native_data_with_continuous_geometry(){
    let bytes=edit(&export(&object_column_source_model()),"word/document.xml",|xml|xml.replace("Flow image","External flow image").replace("Left current text","External column text"));
    let data=reopen(&bytes);let text=data["blocks"].to_string();assert!(text.contains("External flow image")&&text.contains("External column text"));
    assert_eq!(data["sectionLayout"][0]["geometry"]["columnCount"],2);assert_eq!(data["sectionLayout"][1]["geometry"]["columnCount"],1);
    assert!(controls(&data).iter().any(|control|control["properties"]["metadata"]["officeStructure"]["kind"]=="columns"));
}

fn unequal_table_row_continuation_model()->Value{
    serde_json::from_str(include_str!("../../../../tests/fixtures/docs/unequal-table-row-continuation.office.json")).unwrap()
}
fn part(bytes:&[u8],name:&str)->String{
    let mut archive=ZipArchive::new(Cursor::new(bytes)).unwrap();let mut result=String::new();
    archive.by_name(name).unwrap().read_to_string(&mut result).unwrap();result
}

#[test]
fn native_docx_keeps_complete_table_rows_and_unequal_section_columns_for_source_continuation(){
    let input=unequal_table_row_continuation_model();let before=input.clone();let bytes=export(&input);let data=reopen(&bytes);assert_eq!(input,before);
    assert_eq!(part(&bytes,"word/document.xml").matches("<w:tr>").count(),10);
    assert_eq!(data["sectionLayout"][0]["geometry"]["columnProperties"],json!([{"width":80.0,"paddingEnd":20.0},{"width":200.0,"paddingEnd":0.0}]));
    assert_eq!(data["sectionLayout"][1]["geometry"]["columnCount"],1);assert!(data["blocks"].to_string().contains("ABCDEFGHIJKL"));
    assert!(data["blocks"].to_string().contains("\"type\":\"table\""));
}

#[test]
fn externally_edited_table_row_content_is_read_from_current_native_xml_before_reflow(){
    let bytes=edit(&export(&unequal_table_row_continuation_model()),"word/document.xml",|xml|xml.replace("ABCDEFGHIJKL","外部😀行内容"));
    let data=reopen(&bytes);assert!(data["blocks"].to_string().contains("外部😀行内容"));
    assert_eq!(part(&bytes,"word/document.xml").matches("<w:tr>").count(),10);
    assert_eq!(data["sectionLayout"][0]["geometry"]["columnCount"],2);assert_eq!(data["sectionLayout"][1]["geometry"]["columnCount"],1);
}

#[test]
fn document_tab_settings_survive_column_group_export_with_native_precedence() {
    let mut source = model();
    source["metadata"] = json!({"documentStyle": {"defaultTabStop": 24.5}});
    assert_eq!(reopen(&export(&source))["defaultTabStopTwips"], 368);
    source["metadata"]["source"] = json!({"metadata": {"defaultTabStopTwips": 451}});
    assert_eq!(reopen(&export(&source))["defaultTabStopTwips"], 451);
    source["metadata"]["source"]["defaultTabStopTwips"] = json!(721);
    assert_eq!(reopen(&export(&source))["defaultTabStopTwips"], 721);
    source["metadata"]["source"]["defaultTabStopTwips"] = json!(0);
    assert!(office_writer::export_docx_bytes(&source.to_string()).is_err());
}

#[test]
fn paragraph_automatic_interval_reopens_separately_from_settings_and_explicit_stops() {
    let mut first = paragraph("custom", "A\tB");
    first["metadata"]["univerBodyParagraphSource"] = json!({"version":1,"paragraph":{"paragraphStyle":{
        "defaultTabStop":12.375,"fixedTabStops":1,"tabStops":[{"offset":20,"alignment":2}]
    }}});
    let data = reopen(&export(&json!({"kind":"document","blocks":[first,paragraph("normal", "C\tD")],
        "metadata":{"source":{"defaultTabStopTwips":720}}})));
    assert_eq!(data["defaultTabStopTwips"], 720);
    let tabs = &data["blocks"][0]["details"]["officeParagraphTabs"];
    assert_eq!(tabs["defaultTabStop"], 12.375);
    assert_eq!(tabs["fixedTabStops"], 1);
    assert_eq!(tabs["stops"][0]["positionTwips"], 300);
    assert!(data["blocks"][1]["details"]["officeParagraphTabs"].get("defaultTabStop").is_none());
}
