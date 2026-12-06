//! Native source contracts; actual Office round trips remain in unified validation.
use super::*;
fn source(chart_ns: &str, main_ns: &str, rel_ns: &str) -> (Value, native::Package) {
    let source = json!({"graphicDataXml":format!("<a:graphicData xmlns:a=\"{main_ns}\" xmlns:c=\"{chart_ns}\" xmlns:r=\"{rel_ns}\" uri=\"{chart_ns}\"><c:chart r:id=\"actual\"/></a:graphicData>"),"chartPartName":"xl/charts/actual.xml"});
    let package = native::Package { version:1, owner_part:"xl/drawings/drawing.xml".into(), relationships:vec![
        native::Relationship{id:"decoy".into(),kind:format!("{rel_ns}/chart"),target:"../charts/decoy.xml".into(),external:false},
        native::Relationship{id:"actual".into(),kind:format!("{rel_ns}/chart"),target:"../charts/actual.xml".into(),external:false}],
        parts:vec![native::Part{part_name:"xl/charts/decoy.xml".into(),content_type:"application/vnd.openxmlformats-officedocument.drawingml.chart+xml".into(),data_base64:opc::encode_resource(b"<decoy/>"),relationships:vec![]},
            native::Part{part_name:"xl/charts/actual.xml".into(),content_type:"application/vnd.openxmlformats-officedocument.drawingml.chart+xml".into(),data_base64:opc::encode_resource(b"<actual/>"),relationships:vec![]}]};
    (source, package)
}
#[test]
fn actual_graphical_relationship_selects_the_root_for_strict_and_transitional_sources() {
    for (chart_ns, main_ns, rel_ns) in [(merge::CHART_NS, office_io_common::sheet_shape::MAIN_NS, office_io_common::sheet_shape::REL_NS),
        (merge::STRICT_CHART_NS,"http://purl.oclc.org/ooxml/drawingml/main", native::STRICT_REL_NS)] {
        let (source, package) = source(chart_ns, main_ns, rel_ns);
        assert_eq!(source_root(&source, &package).unwrap(), 1);
    }
}
#[test]
fn a_claimed_decoy_cannot_replace_the_actual_graphical_target() {
    let (mut source, package) = source(merge::CHART_NS, office_io_common::sheet_shape::MAIN_NS, office_io_common::sheet_shape::REL_NS);
    source["chartPartName"] = json!("xl/charts/decoy.xml");
    assert!(source_root(&source, &package).unwrap_err().message.contains("actual graphical target"));
}
#[test]
fn wrong_type_and_competing_graphical_references_are_rejected() {
    let (mut source, mut package) = source(merge::CHART_NS, office_io_common::sheet_shape::MAIN_NS, office_io_common::sheet_shape::REL_NS);
    package.parts[1].content_type = "image/png".into(); assert!(source_root(&source, &package).is_err());
    package.parts[1].content_type = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml".into();
    source["graphicDataXml"] = json!(source["graphicDataXml"].as_str().unwrap().replace("</a:graphicData>","<c:chart r:id=\"decoy\"/></a:graphicData>"));
    assert!(source_root(&source, &package).is_err());
}
