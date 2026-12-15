//! Draft typed graphical ownership and relationship contracts.
use super::*;
use office_io_common::conditional_format_xml as xml;
use std::io::{Cursor, Read};
use zip::ZipArchive;
fn package(main_ns: &str, chart_ns: &str, rel_ns: &str) -> (native_package::Package, Element) {
    let graphic = xml::parse(&format!("<a:graphicData xmlns:a=\"{main_ns}\" xmlns:c=\"{chart_ns}\" xmlns:r=\"{rel_ns}\" uri=\"{chart_ns}\"><c:chart r:id=\"actual\"/></a:graphicData>")).unwrap();
    let package = native_package::Package {
        version: 1,
        owner_part: "word/header2.xml".into(),
        relationships: vec![
            native_package::Relationship {
                id: "decoy".into(),
                kind: format!("{rel_ns}/chart"),
                target: "charts/decoy.xml".into(),
                external: false,
            },
            native_package::Relationship {
                id: "actual".into(),
                kind: format!("{rel_ns}/chart"),
                target: "charts/actual.xml".into(),
                external: false,
            },
        ],
        parts: vec![
            native_package::Part {
                part_name: "word/charts/decoy.xml".into(),
                content_type: CHART_MIME.into(),
                data_base64: opc::encode_resource(b"<decoy/>"),
                relationships: vec![],
            },
            native_package::Part {
                part_name: "word/charts/actual.xml".into(),
                content_type: CHART_MIME.into(),
                data_base64: opc::encode_resource(b"<actual/>"),
                relationships: vec![],
            },
        ],
    };
    (package, graphic)
}
#[test]
fn strict_and_transitional_chart_graphics_select_the_actual_relationship() {
    for (main_ns, chart_ns, rel_ns) in [
        (
            shapes::MAIN_NS,
            chart_native_merge::CHART_NS,
            shapes::REL_NS,
        ),
        (
            "http://purl.oclc.org/ooxml/drawingml/main",
            chart_native_merge::STRICT_CHART_NS,
            native_package::STRICT_REL_NS,
        ),
    ] {
        let (package, graphic) = package(main_ns, chart_ns, rel_ns);
        assert_eq!(
            root_part(&package, &graphic).unwrap().part_name,
            "word/charts/actual.xml"
        );
    }
}
#[test]
fn wrong_graphical_type_and_competing_roots_do_not_become_a_chart_author() {
    let (mut package, graphic) = package(
        shapes::MAIN_NS,
        chart_native_merge::CHART_NS,
        shapes::REL_NS,
    );
    package.parts[1].content_type = "image/png".into();
    assert!(root_part(&package, &graphic).is_err());
    package.parts[1].content_type = CHART_MIME.into();
    let competing = xml::parse(&graphic.render().replace(
        "</a:graphicData>",
        "<c:chart r:id=\"decoy\"/></a:graphicData>",
    ))
    .unwrap();
    assert!(root_part(&package, &competing).is_err());
    let wrong = xml::parse(&graphic.render().replace(
        "uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"",
        "uri=\"urn:wrong\"",
    ))
    .unwrap();
    assert!(root_part(&package, &wrong).is_err());
}

#[test]
fn active_workbook_follows_the_typed_relation_and_does_not_guess_from_retained_parts() {
    for rel_ns in [shapes::REL_NS, native_package::STRICT_REL_NS] {
        let (mut packet, _) = package(shapes::MAIN_NS, chart_native_merge::CHART_NS, rel_ns);
        for name in ["retired.xlsx", "active.xlsx"] {
            packet.parts.push(native_package::Part {
                part_name: format!("word/embeddings/{name}"),
                content_type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    .into(),
                data_base64: opc::encode_resource(name.as_bytes()),
                relationships: vec![],
            });
            packet.parts[1]
                .relationships
                .push(native_package::Relationship {
                    id: name.into(),
                    kind: format!("{rel_ns}/package"),
                    target: format!("../embeddings/{name}"),
                    external: false,
                });
        }
        let root = chart_xml::parse(&format!(
            r#"<c:chartSpace xmlns:c="{}" xmlns:r="{rel_ns}"><c:externalData r:id="active.xlsx"/></c:chartSpace>"#,
            chart_xml::CHART_NS,
        )).unwrap();
        let active = embedded_workbook(&packet, &packet.parts[1], &root)
            .unwrap()
            .unwrap();
        assert_eq!(active.part_name, "word/embeddings/active.xlsx");
        packet.parts[1].relationships[1].external = true;
        assert!(
            embedded_workbook(&packet, &packet.parts[1], &root)
                .unwrap()
                .is_none()
        );
        packet.parts[1].relationships[1].external = false;
        packet.parts[1].relationships[1].kind = format!("{rel_ns}/image");
        assert!(embedded_workbook(&packet, &packet.parts[1], &root).is_err());
        packet.parts[1].relationships.pop();
        assert!(embedded_workbook(&packet, &packet.parts[1], &root).is_err());
    }
}

fn save_chart(chart: Value) -> Vec<u8> {
    let document = json!({
        "kind":"document", "id":"doc", "name":"Current chart source",
        "page":{"width":816,"height":1056,"marginTop":72,"marginBottom":72,"marginLeft":72,"marginRight":72},
        "blocks":[{"id":"body","type":"paragraph","style":{"align":"left","lineHeight":1.5},
            "runs":[{"id":"chart-run","text":"\u{fffc}",
                "metadata":{"chartAtom":{"version":1,"chartId":"word-chart","runId":"chart-run"}}}]}],
        "charts":[chart]
    });
    let (bytes, _) = office_writer::export_docx_bytes(&document.to_string()).unwrap();
    bytes
}

fn save_reopen_chart(chart: Value) -> Value {
    reopen_chart(&save_chart(chart))
}

fn reopen_chart(bytes: &[u8]) -> Value {
    let result = crate::parser::parse_office_bytes(bytes, "current-workbook.docx").unwrap();
    let parsed = serde_json::to_value(result).unwrap();
    let charts = parsed["payload"]["data"]["documentCharts"]
        .as_array()
        .unwrap();
    assert_eq!(charts.len(), 1);
    let mut restored = charts[0].clone();
    assert_eq!(restored["id"], "word-chart");
    restored["metadata"]
        .as_object_mut()
        .unwrap()
        .remove("officeDocumentDrawingCarrierId");
    restored
}

fn selected_sheet(chart: &Value) -> String {
    let source = &chart["metadata"]["officeDocumentChartSource"];
    let packet: native_package::Package =
        serde_json::from_value(source["package"].clone()).unwrap();
    let graphic = xml::parse(source["graphicDataXml"].as_str().unwrap()).unwrap();
    let part = root_part(&packet, &graphic).unwrap();
    let root = chart_xml::parse(&source_xml(part).unwrap()).unwrap();
    let active = embedded_workbook(&packet, part, &root).unwrap().unwrap();
    assert_eq!(
        source["embeddedWorkbookPartName"].as_str(),
        Some(active.part_name.as_str())
    );
    assert!(
        source["dataReferences"]
            .as_array()
            .unwrap()
            .iter()
            .any(|item| item["kind"] == "points")
    );
    let bytes = native_package::decode(&active.data_base64).unwrap();
    let mut book = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
    let mut sheet = String::new();
    book.by_name("xl/worksheets/sheet1.xml")
        .unwrap()
        .read_to_string(&mut sheet)
        .unwrap();
    sheet
}

#[test]
fn saved_chart_reopens_with_current_workbook_after_creation_data_edit_and_title_edit() {
    let mut chart = save_reopen_chart(json!({
        "id":"word-chart", "type":"bar", "title":"Initial title", "revision":0,
        "data":{"fields":["Region","Amount"],"records":[["East",127],["West",230]]},
        "categoryField":0, "valueFields":[1], "options":{}, "legend":{"visible":true,"position":"bottom"},
        "geometry":{"width":300,"height":180,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":0,"f":0}},
        "placement":{"anchor":{"paragraphId":"body","runId":"chart-run"},"wrappingStyle":"inline"}
    }));
    assert!(selected_sheet(&chart).contains(">127<"));
    chart["data"]["records"][0][1] = json!(7654);
    chart["revision"] = json!(1);
    let mut edited = save_reopen_chart(chart);
    assert_eq!(edited["revision"], 1);
    assert_eq!(edited["data"]["records"][0][1], 7654);
    assert!(selected_sheet(&edited).contains(">7654<"));
    let before_title = selected_sheet(&edited);
    let active_name = |chart: &Value| {
        chart["metadata"]["officeDocumentChartSource"]["embeddedWorkbookPartName"]
            .as_str()
            .unwrap()
            .rsplit('/')
            .next()
            .unwrap()
            .to_owned()
    };
    let edited_name = active_name(&edited);
    edited["title"] = json!("Renamed");
    let renamed = save_reopen_chart(edited);
    assert_eq!(renamed["title"], "Renamed");
    assert_eq!(selected_sheet(&renamed), before_title);
    assert!(selected_sheet(&renamed).contains(">7654<"));
    assert_eq!(active_name(&renamed), edited_name);
    let again = save_reopen_chart(renamed);
    assert_eq!(active_name(&again), edited_name);
    assert_eq!(selected_sheet(&again), before_title);
}

#[test]
fn missing_group_mapping_cannot_borrow_the_only_other_graphic() {
    let (_, graphic) = package(
        shapes::MAIN_NS,
        chart_native_merge::CHART_NS,
        shapes::REL_NS,
    );
    let drawing = xml::parse(&format!("<drawing>{}</drawing>", graphic.render())).unwrap();
    let empty_zip = [0x50_u8, 0x4b, 5, 6]
        .into_iter()
        .chain([0; 18])
        .collect::<Vec<_>>();
    let mut archive = DrawingArchive::open(&empty_zip).expect("empty chart package");
    let mut author = json!({"id":"missing","metadata":{"officeDocumentChartSource":{
        "embeddedWorkbookPartName":"old.xlsx","embeddedWorkbookRelationshipId":"oldId","version":1,
        "linkedWorkbookRelationshipId":"retired","linkedWorkbookRefresh":{"version":1}
    }}});
    let mut warnings = Vec::new();
    restore_saved_source(
        &mut archive,
        "word/document.xml",
        &drawing,
        SavedChartOwner::GroupMember(None),
        &mut author,
        None,
        &mut warnings,
    );
    assert!(warnings[0].contains("group chart mapping"));
    let source = &author["metadata"]["officeDocumentChartSource"];
    assert!(source.get("embeddedWorkbookPartName").is_none());
    assert!(source.get("embeddedWorkbookRelationshipId").is_none());
    assert!(
        source.get("linkedWorkbookRelationshipId").is_none(),
        "stale link must not refresh"
    );
    assert!(
        source.get("linkedWorkbookRefresh").is_none(),
        "remove obsolete cache provenance"
    );
    assert_eq!(source["version"], 1);
}

#[test]
fn a_changed_chart_keeps_its_physical_owner_but_publishes_current_xml_and_sheet_values() {
    let old = json!({
        "id":"word-chart", "title":"Stale title", "name":"Diagram 2", "selectable":false,
        "geometry":{"width":240,"height":130}, "placement":{"wrappingStyle":"inline"},
        "data":{"records":[["North",1]]}, "revision":21,
        "metadata":{"officeDocumentChartSource":{"embeddedWorkbookPartName":"retired.xlsx"}}
    });
    let mut current = json!({
        "id":"transient", "title":"Edited by Word", "data":{"records":[["North",87]]},
        "revision":0, "metadata":{"officeDocumentChartSource":{"embeddedWorkbookPartName":"current.xlsx"}}
    });
    restore_chart_frame(&mut current, &old);
    assert_eq!(current["id"], old["id"]);
    assert_eq!(current["placement"], old["placement"]);
    assert_eq!(current["geometry"], old["geometry"]);
    assert_eq!(current["selectable"], false);
    assert_eq!(current["title"], "Edited by Word");
    assert_eq!(current["data"]["records"][0][1], 87);
    let active = &current["metadata"]["officeDocumentChartSource"];
    assert_eq!(active["embeddedWorkbookPartName"], "current.xlsx");
    assert_eq!(active["baseline"], contract::semantic(&current));
}

#[test]
fn standalone_frame_resolution_accepts_one_affine_chart_and_rejects_competing_frames() {
    let (_, graphic) = package(
        shapes::MAIN_NS,
        chart_native_merge::CHART_NS,
        shapes::REL_NS,
    );
    let frame = |id: u32| {
        format!(
            r#"<wpg:graphicFrame><wpg:cNvPr id="{id}"/>{}</wpg:graphicFrame>"#,
            graphic.render()
        )
    };
    let drawing = |frames: String| {
        xml::parse(&format!(
            r#"<wpg:wgp xmlns:wpg="{}">{frames}</wpg:wgp>"#,
            contract::WPG_NS
        ))
        .unwrap()
    };
    assert!(saved_graphic(&drawing(frame(7)), SavedChartOwner::Standalone).is_ok());
    let pair = drawing(frame(7) + &frame(8));
    assert!(saved_graphic(&pair, SavedChartOwner::Standalone).is_err());
    assert!(saved_graphic(&pair, SavedChartOwner::GroupMember(Some(8))).is_ok());
    assert!(saved_graphic(&pair, SavedChartOwner::GroupMember(Some(9))).is_err());
    let duplicate = drawing(frame(7) + &frame(7));
    assert!(saved_graphic(&duplicate, SavedChartOwner::GroupMember(Some(7))).is_err());
}

/// Replace only physical chart resources, leaving the original drawing and
/// author snapshot intact, as when another editor updates an existing chart.
fn replace_chart_parts(original: &[u8], replacement: &[u8], parts: &[&str]) -> Vec<u8> {
    use std::io::Write;
    use zip::ZipWriter;
    use zip::write::SimpleFileOptions;
    let mut archive = ZipArchive::new(Cursor::new(original)).unwrap();
    let mut edited = ZipArchive::new(Cursor::new(replacement)).unwrap();
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let mut replaced = Vec::new();
    for index in 0..archive.len() {
        let mut source = archive.by_index(index).unwrap();
        let name = source.name().unwrap().into_owned();
        let mut bytes = Vec::new();
        if parts.contains(&name.as_str()) {
            edited
                .by_name(&name)
                .unwrap()
                .read_to_end(&mut bytes)
                .unwrap();
            replaced.push(name.clone());
        } else {
            source.read_to_end(&mut bytes).unwrap();
        }
        writer
            .start_file(name, SimpleFileOptions::default())
            .unwrap();
        writer.write_all(&bytes).unwrap();
    }
    assert_eq!(replaced.len(), parts.len());
    writer.finish().unwrap().into_inner()
}

#[test]
fn external_chart_or_workbook_edit_survives_reopen_and_resave_with_original_frame() {
    let chart = json!({
        "id":"word-chart", "type":"bar", "name":"Original frame", "title":"Original title", "revision":9,
        "data":{"fields":["Region","Amount"],"records":[["East",127],["West",230]]},
        "categoryField":0, "valueFields":[1], "options":{}, "legend":{"visible":true,"position":"bottom"},
        "geometry":{"width":300,"height":180,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":0,"f":0}},
        "placement":{"anchor":{"paragraphId":"body","runId":"chart-run"},"wrappingStyle":"inline"}
    });
    let original = save_chart(chart.clone());
    let before = reopen_chart(&original);
    let source = &before["metadata"]["officeDocumentChartSource"];
    let xml = source["chartPartName"].as_str().unwrap();
    let book = source["embeddedWorkbookPartName"].as_str().unwrap();
    let mut updated = chart;
    updated["title"] = json!("Edited title");
    updated["data"]["records"][0][1] = json!(7654);
    let edited = save_chart(updated);
    for (parts, title) in [
        (vec![book], "Original title"),
        (vec![xml, book], "Edited title"),
    ] {
        let changed = replace_chart_parts(&original, &edited, &parts);
        let current = reopen_chart(&changed);
        let previous = &current["metadata"]["retainedChartAuthors"][0];
        assert_eq!(previous["title"], "Original title");
        assert_eq!(previous["data"]["records"][0][1].as_f64(), Some(127.0));
        let saved = save_reopen_chart(current.clone());
        for actual in [&current, &saved] {
            for field in ["id", "name", "geometry", "placement"] {
                assert_eq!(actual[field], before[field]);
            }
            assert_eq!(actual["title"], title);
            assert_eq!(actual["data"]["records"][0][1].as_f64(), Some(7654.0));
            assert!(selected_sheet(actual).contains(">7654<"));
            assert_eq!(
                actual["metadata"]["officeDocumentChartSource"]["baseline"],
                contract::semantic(actual)
            );
        }
    }
}

#[test]
fn competing_strict_and_transitional_ids_are_ambiguous_even_with_a_valid_first_id() {
    let (mut packet, graphic) = package(
        shapes::MAIN_NS,
        chart_native_merge::CHART_NS,
        shapes::REL_NS,
    );
    let competing = xml::parse(&graphic.render().replace(
        "r:id=",
        &format!(
            r#"xmlns:s="{}" s:id="decoy" r:id="#,
            native_package::STRICT_REL_NS
        ),
    ))
    .unwrap();
    assert!(root_part(&packet, &competing).is_err());
    packet.parts[1]
        .relationships
        .push(native_package::Relationship {
            id: "actual".into(),
            kind: format!("{}/package", shapes::REL_NS),
            target: "https://example.invalid/book.xlsx".into(),
            external: true,
        });
    let chart = chart_xml::parse(&format!(
        r#"<c:chartSpace xmlns:c="{}" xmlns:r="{}" xmlns:s="{}"><c:externalData r:id="actual" s:id="other"/></c:chartSpace>"#,
        chart_xml::CHART_NS, shapes::REL_NS, native_package::STRICT_REL_NS)).unwrap();
    assert!(embedded_workbook(&packet, &packet.parts[1], &chart).is_err());
}

#[test]
fn unavailable_group_binding_keeps_a_replayable_package_until_the_next_native_reopen() {
    let mut chart = save_reopen_chart(json!({
        "id":"word-chart", "type":"bar", "title":"Saved", "revision":0,
        "data":{"fields":["Region","Amount"],"records":[["East",127],["West",230]]},
        "categoryField":0, "valueFields":[1], "options":{}, "legend":{"visible":true,"position":"bottom"},
        "geometry":{"width":300,"height":180,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":0,"f":0}},
        "placement":{"anchor":{"paragraphId":"body","runId":"chart-run"},"wrappingStyle":"inline"}
    }));
    let before = selected_sheet(&chart);
    let empty = [0x50_u8, 0x4b, 5, 6]
        .into_iter()
        .chain([0; 18])
        .collect::<Vec<_>>();
    let mut archive = DrawingArchive::open(&empty).expect("empty chart package");
    let mut warnings = Vec::new();
    restore_saved_source(
        &mut archive,
        "word/document.xml",
        &xml::parse("<drawing/>").unwrap(),
        SavedChartOwner::GroupMember(None),
        &mut chart,
        None,
        &mut warnings,
    );
    assert_eq!(warnings.len(), 1);
    let source = &chart["metadata"]["officeDocumentChartSource"];
    assert!(source.get("embeddedWorkbookPartName").is_none());
    assert!(source.get("embeddedWorkbookRelationshipId").is_none());
    chart["title"] = json!("After mapping loss");
    let restored = save_reopen_chart(chart);
    assert_eq!(restored["title"], "After mapping loss");
    assert_eq!(selected_sheet(&restored), before);
    assert!(
        restored["metadata"]["officeDocumentChartSource"]["embeddedWorkbookRelationshipId"]
            .is_string()
    );
}
