//! Deferred section-column geometry/native XML contracts; no execution in this batch.
use super::*;
use office_io_common::chart_xml;

fn paragraph()->Value{json!({"id":"body","type":"paragraph","runs":[{"text":"Current body"}],"style":{}})}
fn model()->Value{json!({"kind":"document","page":{"width":600,"height":800,"marginLeft":50,"marginRight":50,"marginTop":40,"marginBottom":40},"blocks":[paragraph()]})}
fn native(plan:&Plan)->chart_xml::Node{chart_xml::parse(&plan.sections[0].columns_xml()).unwrap()}
fn close(left:f64,right:f64){assert!((left-right).abs()<1e-6,"{left} != {right}");}
fn column_values(node:&chart_xml::Node)->Vec<(u32,u32)>{node.children.iter().filter(|node|node.name=="col"&&node.namespace.as_deref()==Some(source_xml::WORD_NAMESPACE))
    .map(|node|(node.attribute_ns(source_xml::WORD_NAMESPACE,"w").unwrap().parse().unwrap(),node.attribute_ns(source_xml::WORD_NAMESPACE,"space").unwrap().parse().unwrap())).collect()}

#[test]
fn shared_fixed_source_fixtures_define_fitted_native_width_and_spacing_without_stretching(){
    let cases:Vec<Value>=serde_json::from_str(include_str!("../../../tests/fixtures/docs/section-column-cases.json")).unwrap();
    for case in cases{
        let mut input=model();input["page"]["width"]=json!(case["available"].as_f64().unwrap()+100.0);input["sectionSetup"]=json!({"columnProperties":case["columns"]});
        let before=input.clone();let plan=Plan::new(&input).unwrap();assert_eq!(input,before);
        let section=&plan.sections[0];let mut x=0.0;
        for (index,column) in section.columns.iter().enumerate(){close(column.width,case["fitted"][index]["width"].as_f64().unwrap());close(column.padding_end,case["fitted"][index]["paddingEnd"].as_f64().unwrap());close(x,case["x"][index].as_f64().unwrap());x+=column.width+column.padding_end;}
        let xml=native(&plan);assert_eq!(xml.attribute_ns(source_xml::WORD_NAMESPACE,"equalWidth"),Some("0"));
        for (index,(width,space)) in column_values(&xml).iter().enumerate(){
            assert_eq!(*width,(case["fitted"][index]["width"].as_f64().unwrap()*15.0).round()as u32);
            let expected=if index+1==section.columns.len(){&case["columns"][index]["paddingEnd"]}else{&case["fitted"][index]["paddingEnd"]};
            assert_eq!(*space,(expected.as_f64().unwrap()*15.0).round()as u32);
        }
    }
}

#[test]
fn current_native_columns_preserve_expanded_unknown_properties_and_foreign_children(){
    let mut input=model();input["sectionSetup"]=json!({"columnProperties":[{"width":100,"paddingEnd":20},{"width":250,"paddingEnd":7}],"columnSource":{"version":1,
      "xml":format!("<q:cols xmlns:q=\"http://purl.oclc.org/ooxml/wordprocessingml/main\" xmlns:f=\"urn:future\" q:equalWidth=\"0\" f:root=\"keep\"><q:col q:w=\"1\" f:col=\"first\"/><q:col q:w=\"2\" f:col=\"second\"/><f:extension f:value=\"keep\"/></q:cols>")}});
    let xml=native(&Plan::new(&input).unwrap());assert_eq!(xml.attribute_ns("urn:future","root"),Some("keep"));
    let columns=xml.children.iter().filter(|node|node.name=="col"&&node.namespace.as_deref()==Some(source_xml::WORD_NAMESPACE)).collect::<Vec<_>>();
    assert_eq!(columns[0].attribute_ns("urn:future","col"),Some("first"));assert_eq!(columns[1].attribute_ns("urn:future","col"),Some("second"));
    assert_eq!(column_values(&xml),vec![(1500,300),(3750,105)]);assert!(xml.children.iter().any(|node|node.namespace.as_deref()==Some("urn:future")&&node.name=="extension"));
}

#[test]
fn switching_to_equal_columns_uses_current_count_and_gap_and_removes_old_author_metadata(){
    let mut input=model();input["sectionSetup"]=json!({"columnProperties":[{"width":400,"paddingEnd":40},{"width":600,"paddingEnd":10}]});
    let source=Plan::new(&input).unwrap().sections[0].columns_xml();
    input["sectionSetup"]=json!({"columnCount":2,"columnGap":30,"columnSource":{"version":1,"xml":source}});
    let plan=Plan::new(&input).unwrap();let xml=native(&plan);assert_eq!(xml.attribute_ns(source_xml::WORD_NAMESPACE,"equalWidth"),Some("1"));
    assert_eq!(xml.attribute_ns(source_xml::WORD_NAMESPACE,"space"),Some("450"));assert!(xml.attribute_ns(AUTHOR_NAMESPACE,"author").is_none());
    assert_eq!(plan.sections[0].columns.len(),2);close(plan.sections[0].columns[0].width,235.0);
}

#[test]
fn fitted_author_intent_records_real_host_and_native_baseline_without_nested_xml_or_duplicate_namespaces(){
    let mut input=model();input["sectionSetup"]=json!({"columnProperties":[{"width":400,"paddingEnd":40},{"width":600,"paddingEnd":10}],"columnSource":{"version":1,
      "xml":format!("<w:cols xmlns:w=\"{}\" xmlns:ovsc=\"urn:occupied\" xmlns:mc=\"urn:occupied-mc\" ovsc:flag=\"keep\"/>",source_xml::WORD_NAMESPACE)}});
    let first=Plan::new(&input).unwrap();let xml=native(&first);let author:Value=serde_json::from_str(xml.attribute_ns(AUTHOR_NAMESPACE,"author").unwrap()).unwrap();
    assert_eq!(author["version"],1);assert_eq!(author["hostTwips"],7500);assert_eq!(author["native"],json!([[3000,0],[4500,150]]));assert_eq!(author["columns"],input["sectionSetup"]["columnProperties"]);
    assert!(author.get("xml").is_none());assert_eq!(xml.attribute_ns("urn:occupied","flag"),Some("keep"));
    input["sectionSetup"]["columnSource"]=json!({"version":1,"xml":first.sections[0].columns_xml()});
    let second=Plan::new(&input).unwrap();let again=native(&second);let next:Value=serde_json::from_str(again.attribute_ns(AUTHOR_NAMESPACE,"author").unwrap()).unwrap();assert_eq!(next,author);
}

#[test]
fn real_body_and_inherited_footnotes_use_the_narrowest_static_column_while_stories_keep_full_width(){
    let mut input=model();input["sectionSetup"]=json!({"columnProperties":[{"width":120,"paddingEnd":20},{"width":350,"paddingEnd":0}]});
    input["blocks"][0]["runs"]=json!([{"text":"1","metadata":{"note":{"type":"footnote","noteId":"note"}}}]);
    input["sectionHeaderFooters"]=json!({"first":{"storyContent":{"header":{"blocks":[paragraph()]}}}});
    let plan=Plan::new(&input).unwrap();close(plan.sections[0].body_width(),120.0);close(plan.note_width(&input,NoteKind::Footnote,"note").unwrap(),120.0);close(plan.story_width("first","header").unwrap(),500.0);
}

#[test]
fn invalid_explicit_column_values_and_unmapped_word_source_fail_before_export(){
    for columns in [json!([]),json!([{"paddingEnd":0}]),json!([{"width":100}]),json!([{"width":0,"paddingEnd":0}]),json!([{"width":100,"paddingEnd":-1}]),json!([{"width":"100","paddingEnd":0}]),json!([{"width":1000001,"paddingEnd":0}])]{
        let mut input=model();input["sectionSetup"]=json!({"columnProperties":columns});assert!(Plan::new(&input).is_err());
    }
    let mut input=model();input["sectionSetup"]=json!({"columnCount":2,"columnProperties":[{"width":100,"paddingEnd":0}]});assert!(Plan::new(&input).is_err());
    for content in ["<w:p/>","<w:col w:w=\"100\"><w:p/></w:col>","<f:future xmlns:f=\"urn:future\"><w:p/></f:future>"]{
        input["sectionSetup"]=json!({"columnSource":{"version":1,"xml":format!("<w:cols xmlns:w=\"{}\">{content}</w:cols>",source_xml::WORD_NAMESPACE)}});assert!(Plan::new(&input).is_err());
    }
}
