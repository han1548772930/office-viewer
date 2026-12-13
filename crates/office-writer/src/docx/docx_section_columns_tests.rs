//! Deferred section-column geometry/native XML contracts; no execution in this batch.
use super::*;
use office_io_common::chart_xml;

fn paragraph() -> Value {
    json!({"id":"body","type":"paragraph","runs":[{"text":"Current body"}],"style":{}})
}
fn model() -> Value {
    json!({"kind":"document","page":{"width":600,"height":800,"marginLeft":50,"marginRight":50,"marginTop":40,"marginBottom":40},"blocks":[paragraph()]})
}
fn native(plan: &Plan) -> chart_xml::Node {
    chart_xml::parse(&plan.sections[0].columns_xml()).unwrap()
}
fn close(left: f64, right: f64) {
    assert!((left - right).abs() < 1e-6, "{left} != {right}");
}
fn column_values(node: &chart_xml::Node) -> Vec<(u32, u32)> {
    node.children
        .iter()
        .filter(|node| {
            node.name == "col" && node.namespace.as_deref() == Some(source_xml::WORD_NAMESPACE)
        })
        .map(|node| {
            (
                node.attribute_ns(source_xml::WORD_NAMESPACE, "w")
                    .unwrap()
                    .parse()
                    .unwrap(),
                node.attribute_ns(source_xml::WORD_NAMESPACE, "space")
                    .unwrap()
                    .parse()
                    .unwrap(),
            )
        })
        .collect()
}

#[test]
fn shared_fixed_source_fixtures_define_fitted_native_width_and_spacing_without_stretching() {
    let cases: Vec<Value> = serde_json::from_str(include_str!(
        "../../../../tests/fixtures/docs/section-column-cases.json"
    ))
    .unwrap();
    for case in cases {
        let mut input = model();
        input["page"]["width"] = json!(case["available"].as_f64().unwrap() + 100.0);
        input["sectionSetup"] = json!({"columnProperties":case["columns"]});
        let before = input.clone();
        let plan = Plan::new(&input).unwrap();
        assert_eq!(input, before);
        let section = &plan.sections[0];
        let mut x = 0.0;
        for (index, column) in section.columns.iter().enumerate() {
            close(
                column.width,
                case["fitted"][index]["width"].as_f64().unwrap(),
            );
            close(
                column.padding_end,
                case["fitted"][index]["paddingEnd"].as_f64().unwrap(),
            );
            close(x, case["x"][index].as_f64().unwrap());
            x += column.width + column.padding_end;
        }
        let xml = native(&plan);
        assert_eq!(
            xml.attribute_ns(source_xml::WORD_NAMESPACE, "equalWidth"),
            Some("0")
        );
        for (index, (width, space)) in column_values(&xml).iter().enumerate() {
            assert_eq!(
                *width,
                (case["fitted"][index]["width"].as_f64().unwrap() * 15.0).round() as u32
            );
            let expected = if index + 1 == section.columns.len() {
                &case["columns"][index]["paddingEnd"]
            } else {
                &case["fitted"][index]["paddingEnd"]
            };
            assert_eq!(*space, (expected.as_f64().unwrap() * 15.0).round() as u32);
        }
    }
}

#[test]
fn current_native_columns_preserve_expanded_unknown_properties_and_foreign_children() {
    let mut input = model();
    input["sectionSetup"] = json!({"columnProperties":[{"width":100,"paddingEnd":20},{"width":250,"paddingEnd":7}],"columnSource":{"version":1,
      "xml":format!("<q:cols xmlns:q=\"http://purl.oclc.org/ooxml/wordprocessingml/main\" xmlns:f=\"urn:future\" q:equalWidth=\"0\" f:root=\"keep\"><q:col q:w=\"1\" f:col=\"first\"/><q:col q:w=\"2\" f:col=\"second\"/><f:extension f:value=\"keep\"/></q:cols>")}});
    let xml = native(&Plan::new(&input).unwrap());
    assert_eq!(xml.attribute_ns("urn:future", "root"), Some("keep"));
    let columns = xml
        .children
        .iter()
        .filter(|node| {
            node.name == "col" && node.namespace.as_deref() == Some(source_xml::WORD_NAMESPACE)
        })
        .collect::<Vec<_>>();
    assert_eq!(columns[0].attribute_ns("urn:future", "col"), Some("first"));
    assert_eq!(columns[1].attribute_ns("urn:future", "col"), Some("second"));
    assert_eq!(column_values(&xml), vec![(1500, 300), (3750, 105)]);
    assert!(xml.children.iter().any(|node|node.namespace.as_deref()==Some("urn:future")&&node.name=="extension"));
}

#[test]
fn switching_to_equal_columns_uses_current_count_and_gap_and_removes_old_author_metadata() {
    let mut input = model();
    input["sectionSetup"] =
        json!({"columnProperties":[{"width":400,"paddingEnd":40},{"width":600,"paddingEnd":10}]});
    let source = Plan::new(&input).unwrap().sections[0].columns_xml();
    input["sectionSetup"] =
        json!({"columnCount":2,"columnGap":30,"columnSource":{"version":1,"xml":source}});
    let plan = Plan::new(&input).unwrap();
    let xml = native(&plan);
    assert_eq!(
        xml.attribute_ns(source_xml::WORD_NAMESPACE, "equalWidth"),
        Some("1")
    );
    assert_eq!(
        xml.attribute_ns(source_xml::WORD_NAMESPACE, "space"),
        Some("450")
    );
    assert!(xml.attribute_ns(AUTHOR_NAMESPACE, "author").is_none());
    assert_eq!(plan.sections[0].columns.len(), 2);
    close(plan.sections[0].columns[0].width, 235.0);
}

#[test]
fn fitted_author_intent_records_real_host_and_native_baseline_without_nested_xml_or_duplicate_namespaces()
 {
    let mut input = model();
    input["sectionSetup"] = json!({"columnProperties":[{"width":400,"paddingEnd":40},{"width":600,"paddingEnd":10}],"columnSource":{"version":1,
      "xml":format!("<w:cols xmlns:w=\"{}\" xmlns:ovsc=\"urn:occupied\" xmlns:mc=\"urn:occupied-mc\" ovsc:flag=\"keep\"/>",source_xml::WORD_NAMESPACE)}});
    let first = Plan::new(&input).unwrap();
    let xml = native(&first);
    let author: Value =
        serde_json::from_str(xml.attribute_ns(AUTHOR_NAMESPACE, "author").unwrap()).unwrap();
    assert_eq!(author["version"], 1);
    assert_eq!(author["hostTwips"], 7500);
    assert_eq!(author["native"], json!([[3000, 0], [4500, 150]]));
    for (actual, expected) in author["columns"].as_array().unwrap().iter().zip(
        input["sectionSetup"]["columnProperties"]
            .as_array()
            .unwrap(),
    ) {
        for property in ["width", "paddingEnd"] {
            close(
                actual[property].as_f64().unwrap(),
                expected[property].as_f64().unwrap(),
            );
        }
    }
    assert!(author.get("xml").is_none());
    assert_eq!(xml.attribute_ns("urn:occupied", "flag"), Some("keep"));
    input["sectionSetup"]["columnSource"] =
        json!({"version":1,"xml":first.sections[0].columns_xml()});
    let second = Plan::new(&input).unwrap();
    let again = native(&second);
    let next: Value =
        serde_json::from_str(again.attribute_ns(AUTHOR_NAMESPACE, "author").unwrap()).unwrap();
    assert_eq!(next, author);
}

#[test]
fn real_body_and_inherited_footnotes_use_the_narrowest_static_column_while_stories_keep_full_width()
{
    let mut input = model();
    input["sectionSetup"] =
        json!({"columnProperties":[{"width":120,"paddingEnd":20},{"width":350,"paddingEnd":0}]});
    input["blocks"][0]["runs"] =
        json!([{"text":"1","metadata":{"note":{"type":"footnote","noteId":"note"}}}]);
    input["sectionHeaderFooters"] =
        json!({"first":{"storyContent":{"header":{"blocks":[paragraph()]}}}});
    let plan = Plan::new(&input).unwrap();
    close(plan.sections[0].body_width(), 120.0);
    close(
        plan.note_width(&input, NoteKind::Footnote, "note").unwrap(),
        120.0,
    );
    close(plan.story_width("first", "header").unwrap(), 500.0);
}

#[test]
fn invalid_explicit_column_values_and_unmapped_word_source_fail_before_export() {
    for columns in [
        json!([]),
        json!([{"paddingEnd":0}]),
        json!([{"width":100}]),
        json!([{"width":0,"paddingEnd":0}]),
        json!([{"width":100,"paddingEnd":-1}]),
        json!([{"width":"100","paddingEnd":0}]),
        json!([{"width":1000001,"paddingEnd":0}]),
    ] {
        let mut input = model();
        input["sectionSetup"] = json!({"columnProperties":columns});
        assert!(Plan::new(&input).is_err());
    }
    let mut input = model();
    input["sectionSetup"] =
        json!({"columnCount":2,"columnProperties":[{"width":100,"paddingEnd":0}]});
    assert!(Plan::new(&input).is_err());
    for content in [
        "<w:p/>",
        "<w:col w:w=\"100\"><w:p/></w:col>",
        "<f:future xmlns:f=\"urn:future\"><w:p/></f:future>",
    ] {
        input["sectionSetup"] = json!({"columnSource":{"version":1,"xml":format!("<w:cols xmlns:w=\"{}\">{content}</w:cols>",source_xml::WORD_NAMESPACE)}});
        assert!(Plan::new(&input).is_err());
    }
}

// Batch 14 shares the actual width datasets with the TypeScript host/Facade
// contracts. These native planner drafts have not been run.
fn shared_host_case(case: &Value) -> Value {
    let widths = case["pageWidths"].as_array().unwrap();
    let reference = case["referenceSection"].as_u64().unwrap() as usize;
    let mut input = json!({"kind":"document","page":{"width":widths[0],"height":1000,"marginTop":50,"marginBottom":50,"marginLeft":50,"marginRight":50},
        "blocks":[],"sectionHeaderFooters":{},"noteSettings":{}});
    let mut blocks = Vec::new();
    for (index, width) in widths.iter().enumerate() {
        let mut setup = json!({"columnGap":20});
        if let Some(columns) = case["columns"][index].as_array() {
            setup["columnProperties"]=json!(columns.iter().enumerate().map(|(column,value)|json!({"width":value,"paddingEnd":if column+1==columns.len(){0}else{20}})).collect::<Vec<_>>());
        }
        if case["suppressedSections"]
            .as_array()
            .is_some_and(|sections| {
                sections
                    .iter()
                    .any(|value| value.as_u64() == Some(index as u64))
            })
        {
            setup["suppressEndnotes"] = json!(true);
        }
        if index == reference && case.get("sectionFootnoteColumns").is_some() {
            setup["noteProperties"] =
                json!({"footnote":{"columnCount":case["sectionFootnoteColumns"]}});
        }
        if index == 0 {
            input["sectionSetup"] = setup;
        } else {
            setup["width"] = width.clone();
            blocks.push(json!({"id":format!("section-{index}"),"type":"sectionBreak","runs":[],"sectionBreak":{"type":"nextPage","setup":setup}}));
        }
        blocks.push(json!({"id":format!("body-{index}"),"type":"paragraph","runs":[{"text":"Body"}],"style":{}}));
    }
    let kind = case["kind"].as_str().unwrap();
    if matches!(kind, "footnote" | "endnote") {
        let run = json!({"text":"1","metadata":{"note":{"type":kind,"noteId":"note"}}});
        if case["referenceInStory"] == true {
            input["sectionHeaderFooters"] = json!({"first":{"storyContent":{"header":{"blocks":[{"id":"header-quote","type":"quote","runs":[],"children":[{"id":"header-ref","type":"paragraph","runs":[run],"style":{}}]}]}}}});
        } else {
            blocks
                .iter_mut()
                .find(|block| block["id"] == format!("body-{reference}"))
                .unwrap()["runs"]
                .as_array_mut()
                .unwrap()
                .push(run);
        }
        let mut settings = json!({});
        if case.get("footnoteColumns").is_some() {
            settings["columnCount"] = case["footnoteColumns"].clone();
        }
        if case.get("position").is_some() {
            settings["position"] = case["position"].clone();
        }
        input["noteSettings"][kind] = settings;
        input[if kind == "footnote" {
            "footnotes"
        } else {
            "endnotes"
        }] = json!({"note":{"id":"note","content":{"blocks":[]}}});
    } else if kind == "story" {
        input["sectionHeaderFooters"] = json!({"first":{"storyContent":{"header":{"blocks":[]}}}});
    }
    input["blocks"] = json!(blocks);
    input
}

#[test]
fn shared_host_width_cases_match_narrowest_fitted_sections_footnote_columns_and_endnote_destinations()
 {
    let cases: Vec<Value> = serde_json::from_str(include_str!(
        "../../../../tests/fixtures/docs/table-host-width-cases.json"
    ))
    .unwrap();
    assert_eq!(cases.len(), 11);
    for case in cases {
        let input = shared_host_case(&case);
        let before = input.clone();
        let plan = Plan::new(&input).unwrap();
        let width = match case["kind"].as_str().unwrap() {
            "body" => {
                plan.sections[case["referenceSection"].as_u64().unwrap() as usize].body_width()
            }
            "story" => plan.story_width("first", "header").unwrap(),
            "noteDecoration" => plan.decoration_width(),
            "footnote" => plan.note_width(&input, NoteKind::Footnote, "note").unwrap(),
            "endnote" => plan.note_width(&input, NoteKind::Endnote, "note").unwrap(),
            _ => unreachable!(),
        };
        assert!(
            (width - case["expectedWidth"].as_f64().unwrap()).abs() < 1e-6,
            "{}: {width}",
            case["name"]
        );
        assert_eq!(input, before);
    }
}

#[test]
fn a_nested_note_inherits_its_real_parent_reference_sections_without_unbounded_expansion() {
    let mut input = model();
    input["sectionSetup"] =
        json!({"columnProperties":[{"width":120,"paddingEnd":20},{"width":350,"paddingEnd":0}]});
    input["blocks"][0]["runs"] =
        json!([{"text":"1","metadata":{"note":{"type":"footnote","noteId":"outer"}}}]);
    input["footnotes"] = json!({"outer":{"id":"outer","content":{"blocks":[{"id":"outer-p","type":"paragraph","runs":[{"text":"i","metadata":{"note":{"type":"endnote","noteId":"inner"}}}]}]}}});
    input["endnotes"] = json!({"inner":{"id":"inner","content":{"blocks":[]}}});
    let plan = Plan::new(&input).unwrap();
    close(
        plan.note_width(&input, NoteKind::Footnote, "outer")
            .unwrap(),
        120.0,
    );
    close(
        plan.note_width(&input, NoteKind::Endnote, "inner").unwrap(),
        120.0,
    );
    assert_eq!(
        plan.note_sections
            .get(&(NoteKind::Endnote, "inner".into()))
            .unwrap(),
        &HashSet::from([0])
    );
    assert_eq!(
        plan.endnote_destination_sections(&input),
        BTreeSet::from([0])
    );
}


#[test]
fn retained_grid_is_local_to_the_marker_and_never_replays_section_history() {
    let mut input = model();
    let xml = r#"<w:sectPr><w:headerReference r:id="rOld"/>
        <w:docGrid w:type="linesAndChars" w:charSpace="-4096" w:linePitch="360"/>
        <w:sectPrChange><w:sectPr><w:docGrid w:linePitch="888"/></w:sectPr></w:sectPrChange>
        </w:sectPr>"#;
    input["metadata"] = json!({
        "officeSectionLayoutOwners":{"version":1,"ids":["first","original"]},
        "source":{"sectionLayout":[{"sectionPropertiesXml":"<w:sectPr/>"},
            {"sectionPropertiesXml":xml}]}
    });
    input["blocks"] = json!([paragraph(), {"id":"new","type":"sectionBreak"},
        {"id":"original","type":"sectionBreak"}]);
    let plan = Plan::new(&input).unwrap();
    assert!(plan.sections[0].grid_xml.is_empty());
    assert!(plan.sections[1].grid_xml.is_empty());
    let grid = &plan.sections[2].grid_xml;
    assert!(grid.contains("-4096") && grid.contains("360"));
    assert!(!grid.contains("888") && !grid.contains("rOld"));
    input["blocks"].as_array_mut().unwrap().pop();
    let deleted = Plan::new(&input).unwrap();
    assert!(deleted.sections.iter().all(|item| item.grid_xml.is_empty()));
}

#[test]
fn native_grid_uses_expanded_names_and_refuses_ambiguous_or_unmapped_content() {
    let mut input = model();
    input["metadata"] = json!({"source":{"sectionLayout":[{}]}});
    let xml = r#"<s:sectPr xmlns:s="http://purl.oclc.org/ooxml/wordprocessingml/main" xmlns:f="urn:foreign">
        <f:docGrid/><s:docGrid s:type="lines" s:linePitch="420"/></s:sectPr>"#;
    input["metadata"]["source"]["sectionLayout"][0]["sectionPropertiesXml"] = json!(xml);
    let plan = Plan::new(&input).unwrap();
    assert!(plan.sections[0].grid_xml.contains("w:linePitch=\"420\""));
    for leaf in [
        "<w:docGrid/><w:docGrid/>",
        "<w:docGrid><w:p/></w:docGrid>",
        "<w:docGrid w:charSpace=\"12px\"/>",
        "<w:docGrid r:id=\"rId1\"/>",
    ] {
        input["metadata"]["source"]["sectionLayout"][0]["sectionPropertiesXml"] =
            json!(format!("<w:sectPr>{leaf}</w:sectPr>"));
        assert!(Plan::new(&input).is_err());
    }
}

#[test]
fn pre_owner_grid_follows_only_a_unique_original_native_break() {
    let mut input = model();
    input["metadata"] = json!({"source":{"documentId":"doc","sectionLayout":[{},
        {"startNodeIndex":12,"sectionPropertiesXml":"<w:sectPr><w:docGrid w:linePitch=\"345\"/></w:sectPr>"}]}});
    input["blocks"] = json!([paragraph(), {"type":"sectionBreak","id":"inserted"},
        {"type":"sectionBreak","id":"local","metadata":{"source":{"id":"doc-section-break-12"}}}]);
    let plan = Plan::new(&input).unwrap();
    assert!(plan.sections[1].grid_xml.is_empty());
    assert!(plan.sections[2].grid_xml.contains("345"));
    input["blocks"][1]["metadata"] = json!({"source":{"id":"doc-section-break-12"}});
    assert!(Plan::new(&input).is_err());
    input["metadata"]["officeSectionLayoutOwners"] = json!({"version":1,"ids":["first","local"]});
    let explicit = Plan::new(&input).unwrap();
    assert!(explicit.sections[1].grid_xml.is_empty());
    assert!(explicit.sections[2].grid_xml.contains("345"));
}

#[test]
fn title_page_spelling_follows_the_owner_and_never_overrides_an_edit() {
    let mut input = model();
    input["blocks"] = json!([paragraph(), {"type":"sectionBreak", "id":"inserted"},
        {"type":"sectionBreak", "id":"stored"}]);
    let xml = r#"<s:sectPr xmlns:s="http://purl.oclc.org/ooxml/wordprocessingml/main" xmlns:f="urn:foreign">
        <f:titlePg s:val="true"/><s:titlePg s:val="off"/><s:docGrid s:linePitch="345"/>
        <s:sectPrChange><s:sectPr><s:titlePg s:val="1"/></s:sectPr></s:sectPrChange></s:sectPr>"#;
    input["metadata"] = json!({"source":{"sectionLayout":[{}, {"sectionPropertiesXml":xml}]},
        "officeSectionLayoutOwners":{"version":1,"ids":["first","stored"]}});
    let plan = Plan::new(&input).unwrap();
    assert_eq!(plan.sections[1].title_page_xml(false), "");
    assert_eq!(plan.sections[2].title_page_xml(false), r#"<w:titlePg w:val="off"/>"#);
    assert_eq!(plan.sections[2].title_page_xml(true), "<w:titlePg/>");
    assert!(plan.sections[2].grid_xml.contains("345"));
    for leaf in [
        r#"<w:titlePg w:val="1"/><w:titlePg w:val="0"/>"#,
        r#"<w:sectPrChange><w:sectPr><w:titlePg w:val="0"/></w:sectPr></w:sectPrChange>"#,
        r#"<w:titlePg w:val="unknown"/>"#,
    ] {
        input["metadata"]["source"]["sectionLayout"][1]["sectionPropertiesXml"] =
            json!(format!("<w:sectPr>{leaf}</w:sectPr>"));
        let fallback = Plan::new(&input).unwrap();
        assert_eq!(fallback.sections[2].title_page_xml(false), "");
        assert_eq!(fallback.sections[2].title_page_xml(true), "<w:titlePg/>");
    }
}

#[test]
fn legacy_unbound_siblings_do_not_block_live_title_setting() {
    let mut input = model();
    input["metadata"] = json!({"source":{"sectionLayout":[{"sectionPropertiesXml":
        "<w:sectPr><x:extension/><w:titlePg w:val='off'/></w:sectPr>"}]}});
    let plan = Plan::new(&input).unwrap();
    assert_eq!(plan.sections[0].title_page_xml(false), "");
    assert_eq!(plan.sections[0].title_page_xml(true), "<w:titlePg/>");
    input["metadata"]["source"]["sectionLayout"][0]["sectionPropertiesXml"] =
        json!("<w:sectPr><x:extension/><w:docGrid w:charSpace='-10'/></w:sectPr>");
    assert!(Plan::new(&input).is_err());
}

#[test]
fn public_section_grid_kind_replaces_only_the_current_type_and_preserves_exact_pitch_and_spacing() {
    let mut input = model();
    input["metadata"] = json!({
        "officeSectionLayoutOwners":{"version":1,"ids":["first","original"]},
        "univerBodyFirstSectionSource":{"gridType":0},
        "source":{"sectionLayout":[{}, {"sectionPropertiesXml":
            "<w:sectPr><w:docGrid w:type='linesAndChars' w:linePitch='0360' w:charSpace='-4096'/></w:sectPr>"}]}
    });
    input["blocks"] = json!([paragraph(), {"id":"before","type":"sectionBreak"},
        {"id":"original","type":"sectionBreak","metadata":{"univerBodySectionSource":{"gridType":3}}}]);
    for (kind, literal) in ["default", "lines", "linesAndChars", "snapToChars"].iter().enumerate() {
        input["blocks"][2]["metadata"]["univerBodySectionSource"]["gridType"] = json!(kind);
        let plan = Plan::new(&input).unwrap();
        assert!(plan.sections[0].grid_xml.contains("w:type=\"default\""));
        assert!(plan.sections[1].grid_xml.is_empty());
        let xml = &plan.sections[2].grid_xml;
        assert_eq!(xml.matches("w:type=").count(), 1);
        assert!(xml.contains(&format!("w:type=\"{literal}\"")));
        assert!(xml.contains("w:linePitch=\"0360\"") && xml.contains("w:charSpace=\"-4096\""));
    }
    for invalid in [json!(4), json!(-1), json!(1.25), json!("1"), json!(false)] {
        input["metadata"]["univerBodyFirstSectionSource"]["gridType"] = invalid;
        assert!(Plan::new(&input).is_err());
    }
}

#[test]
fn arbitrary_legacy_ids_resolve_only_from_a_complete_original_body_marker_sequence() {
    let mut input = model();
    input["metadata"] = json!({"source":{"documentId":"doc","sectionLayout":[{},
        {"sectionPropertiesXml":"<w:sectPr><w:docGrid w:linePitch='110'/></w:sectPr>"},
        {"sectionPropertiesXml":"<w:sectPr><w:docGrid w:linePitch='220'/></w:sectPr>"}],
        "blocks":[{"id":"old-a","details":{"sectionBreak":{"type":"nextPage"}}},
                  {"id":"story","sourceRefs":[{"story":"header"}],"sectionBreak":{"type":"continuous"}},
                  {"id":"old-b","sectionBreak":{"type":"continuous"}}]}});
    input["blocks"] = json!([paragraph(),
        {"id":"current-b","type":"sectionBreak","metadata":{"source":{"id":"old-b"}}},
        {"id":"inserted","type":"sectionBreak"},
        {"id":"current-a","type":"sectionBreak","metadata":{"source":{"id":"old-a"}}}]);
    let plan = Plan::new(&input).unwrap();
    assert!(plan.sections[1].grid_xml.contains("220"));
    assert!(plan.sections[2].grid_xml.is_empty());
    assert!(plan.sections[3].grid_xml.contains("110"));
    let mut incomplete = input.clone();
    incomplete["metadata"]["source"]["blocks"].as_array_mut().unwrap().pop();
    assert!(Plan::new(&incomplete).is_err());
    let mut duplicate = input.clone();
    duplicate["metadata"]["source"]["blocks"][2]["id"] = json!("old-a");
    assert!(Plan::new(&duplicate).is_err());
    input["blocks"][2]["id"] = json!("doc-section-break-12");
    assert!(Plan::new(&input).is_err());
}

#[test]
fn public_splices_rebind_native_first_and_distinguish_removed_from_unresolved() {
    let mut input = model();
    input["metadata"] = json!({"source":{"sectionLayout":[
        {"sectionPropertiesXml":"<w:sectPr><w:docGrid w:linePitch='321'/></w:sectPr>"},
        {"sectionPropertiesXml":"<w:sectPr><w:docGrid w:linePitch='654'/></w:sectPr>"}]},
        "officeSectionLayoutOwners":{"version":1,"ids":["moved","first"]}});
    input["blocks"] = json!([paragraph(), {"id":"moved","type":"sectionBreak"}]);
    let plan = Plan::new(&input).unwrap();
    assert!(plan.sections[0].grid_xml.contains("654"));
    assert!(plan.sections[1].grid_xml.contains("321"));
    input["metadata"]["officeSectionLayoutOwners"]["ids"][0] = json!(null);
    assert!(Plan::new(&input).is_err());
    input["metadata"]["officeSectionLayoutOwners"]["removed"] = json!([0]);
    let plan = Plan::new(&input).unwrap();
    assert!(plan.sections[0].grid_xml.contains("654"));
    assert!(plan.sections[1].grid_xml.is_empty());
    for invalid in [json!([0,0]), json!([1]), json!([2]), json!([-1])] {
        input["metadata"]["officeSectionLayoutOwners"]["removed"] = invalid;
        assert!(Plan::new(&input).is_err());
    }
}


#[test]
fn signed_character_grid_and_twip_pitch_overlay_only_changed_native_values() {
    let mut input = model();
    input["metadata"] = json!({
        "officeSectionLayoutOwners":{"version":1,"ids":["first"]},
        "univerBodyFirstSectionSource":{"gridType":2,"charSpace":-1.5,"linePitch":24},
        "source":{"sectionLayout":[{"sectionPropertiesXml":
            "<w:sectPr><w:docGrid w:type='linesAndChars' w:linePitch='0360' w:charSpace='-4096'/></w:sectPr>"}]}
    });
    let plan = Plan::new(&input).unwrap();
    assert!(plan.sections[0].grid_xml.contains(r#"w:linePitch="0360""#));
    assert!(plan.sections[0].grid_xml.contains(r#"w:charSpace="-4608""#));
    input["metadata"]["univerBodyFirstSectionSource"] = json!({"gridType":1,"linePitch":27.2,"charSpace":0});
    let plan = Plan::new(&input).unwrap();
    assert!(plan.sections[0].grid_xml.contains(r#"w:linePitch="408""#));
    assert!(plan.sections[0].grid_xml.contains(r#"w:charSpace="0""#));
    for raw in [json!(true), json!("3"), json!(1e12)] {
        input["metadata"]["univerBodyFirstSectionSource"]["charSpace"] = raw;
        assert!(Plan::new(&input).is_err());
    }
}
