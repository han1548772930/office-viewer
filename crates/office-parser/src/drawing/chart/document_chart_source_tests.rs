//! Draft typed graphical ownership and relationship contracts.
use super::*;
fn package(main_ns: &str, chart_ns: &str, rel_ns: &str) -> (native_package::Package, Element) {
    let graphic = xml::parse(&format!("<a:graphicData xmlns:a=\"{main_ns}\" xmlns:c=\"{chart_ns}\" xmlns:r=\"{rel_ns}\" uri=\"{chart_ns}\"><c:chart r:id=\"actual\"/></a:graphicData>")).unwrap();
    let package = native_package::Package { version: 1, owner_part: "word/header2.xml".into(), relationships: vec![
        native_package::Relationship { id:"decoy".into(),kind:format!("{rel_ns}/chart"),target:"charts/decoy.xml".into(),external:false },
        native_package::Relationship { id:"actual".into(),kind:format!("{rel_ns}/chart"),target:"charts/actual.xml".into(),external:false }],
        parts:vec![native_package::Part { part_name:"word/charts/decoy.xml".into(),content_type:CHART_MIME.into(),data_base64:opc::encode_resource(b"<decoy/>"),relationships:vec![] },
            native_package::Part { part_name:"word/charts/actual.xml".into(),content_type:CHART_MIME.into(),data_base64:opc::encode_resource(b"<actual/>"),relationships:vec![] }] };
    (package, graphic)
}
#[test]
fn strict_and_transitional_chart_graphics_select_the_actual_relationship() {
    for (main_ns, chart_ns, rel_ns) in [(shapes::MAIN_NS, chart_native_merge::CHART_NS, shapes::REL_NS),
        ("http://purl.oclc.org/ooxml/drawingml/main", chart_native_merge::STRICT_CHART_NS, native_package::STRICT_REL_NS)] {
        let (package, graphic) = package(main_ns, chart_ns, rel_ns);
        assert_eq!(root_part(&package, &graphic).unwrap().part_name, "word/charts/actual.xml");
    }
}
#[test]
fn wrong_graphical_type_and_competing_roots_do_not_become_a_chart_author() {
    let (mut package, graphic) = package(shapes::MAIN_NS, chart_native_merge::CHART_NS, shapes::REL_NS);
    package.parts[1].content_type = "image/png".into(); assert!(root_part(&package, &graphic).is_err());
    package.parts[1].content_type = CHART_MIME.into();
    let competing = xml::parse(&graphic.render().replace("</a:graphicData>", "<c:chart r:id=\"decoy\"/></a:graphicData>")).unwrap();
    assert!(root_part(&package, &competing).is_err());
    let wrong = xml::parse(&graphic.render().replace("uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"", "uri=\"urn:wrong\"")).unwrap();
    assert!(root_part(&package, &wrong).is_err());
}


#[test]
fn active_workbook_follows_the_typed_relation_and_does_not_guess_from_retained_parts() {
    for rel_ns in [shapes::REL_NS, native_package::STRICT_REL_NS] {
        let (mut packet, _) = package(shapes::MAIN_NS, chart_native_merge::CHART_NS, rel_ns);
        for name in ["retired.xlsx", "active.xlsx"] {
            packet.parts.push(native_package::Part {
                part_name: format!("word/embeddings/{name}"),
                content_type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet".into(),
                data_base64: opc::encode_resource(name.as_bytes()),
                relationships: vec![],
            });
            packet.parts[1].relationships.push(native_package::Relationship {
                id: name.into(), kind: format!("{rel_ns}/package"),
                target: format!("../embeddings/{name}"), external: false,
            });
        }
        let root = chart_xml::parse(&format!(
            r#"<c:chartSpace xmlns:c="{}" xmlns:r="{rel_ns}"><c:externalData r:id="active.xlsx"/></c:chartSpace>"#,
            chart_xml::CHART_NS,
        )).unwrap();
        let active = embedded_workbook(&packet, &packet.parts[1], &root).unwrap().unwrap();
        assert_eq!(active.part_name, "word/embeddings/active.xlsx");
        packet.parts[1].relationships[1].external = true;
        assert!(embedded_workbook(&packet, &packet.parts[1], &root).unwrap().is_none());
        packet.parts[1].relationships[1].external = false;
        packet.parts[1].relationships[1].kind = format!("{rel_ns}/image");
        assert!(embedded_workbook(&packet, &packet.parts[1], &root).is_err());
        packet.parts[1].relationships.pop();
        assert!(embedded_workbook(&packet, &packet.parts[1], &root).is_err());
    }
}

fn save_reopen_chart(chart: Value) -> Value {
    let document = json!({
        "kind":"document", "id":"doc", "name":"Current chart source",
        "page":{"width":816,"height":1056,"marginTop":72,"marginBottom":72,"marginLeft":72,"marginRight":72},
        "blocks":[{"id":"body","type":"paragraph","style":{"align":"left","lineHeight":1.5},
            "runs":[{"id":"chart-run","text":"\u{fffc}",
                "metadata":{"chartAtom":{"version":1,"chartId":"word-chart","runId":"chart-run"}}}]}],
        "charts":[chart]
    });
    let (bytes, _) = office_writer::export_docx_bytes(&document.to_string()).unwrap();
    let result = crate::parser::parse_office_bytes(&bytes, "current-workbook.docx").unwrap();
    let parsed = serde_json::to_value(result).unwrap();
    let charts = parsed["payload"]["data"]["documentCharts"].as_array().unwrap();
    assert_eq!(charts.len(), 1);
    let mut restored = charts[0].clone();
    assert_eq!(restored["id"], "word-chart");
    restored["metadata"].as_object_mut().unwrap().remove("officeDocumentDrawingCarrierId");
    restored
}

fn selected_sheet(chart: &Value) -> String {
    let source = &chart["metadata"]["officeDocumentChartSource"];
    let packet: native_package::Package = serde_json::from_value(source["package"].clone()).unwrap();
    let graphic = xml::parse(source["graphicDataXml"].as_str().unwrap()).unwrap();
    let part = root_part(&packet, &graphic).unwrap();
    let root = chart_xml::parse(&source_xml(part).unwrap()).unwrap();
    let active = embedded_workbook(&packet, part, &root).unwrap().unwrap();
    assert_eq!(source["embeddedWorkbookPartName"].as_str(), Some(active.part_name.as_str()));
    assert!(source["dataReferences"].as_array().unwrap().iter().any(|item| item["kind"] == "points"));
    let bytes = native_package::decode(&active.data_base64).unwrap();
    let mut book = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
    let mut sheet = String::new();
    book.by_name("xl/worksheets/sheet1.xml").unwrap().read_to_string(&mut sheet).unwrap();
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
    edited["title"] = json!("Renamed");
    let renamed = save_reopen_chart(edited);
    assert_eq!(renamed["title"], "Renamed");
    assert_eq!(selected_sheet(&renamed), before_title);
    assert!(selected_sheet(&renamed).contains(">7654<"));
}
