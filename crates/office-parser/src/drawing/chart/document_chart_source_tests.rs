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
