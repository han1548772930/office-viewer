//! Draft source-selection contracts; runtime and independent Office acceptance
//! are performed by the final unified validation phase.
use super::*;
use office_io_common::conditional_format_xml as xml;

fn frame(id: &str) -> String {
    format!("<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id=\"7\"/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri=\"{}\"><c:chart r:id=\"{id}\"/></a:graphicData></a:graphic></xdr:graphicFrame>", chart::CHART_NS)
}
fn drawing(body: &str) -> Element {
    xml::parse(&format!("<xdr:wsDr xmlns:xdr=\"{}\" xmlns:a=\"{}\" xmlns:c=\"{}\" xmlns:r=\"{}\" xmlns:mc=\"{MC_NS}\" xmlns:f=\"urn:foreign\">{body}</xdr:wsDr>",
        sheet_shape::DRAWING_NS, sheet_shape::MAIN_NS, chart::CHART_NS, sheet_shape::REL_NS)).unwrap()
}
#[test]
fn foreign_frames_charts_and_extension_payloads_do_not_consume_chart_ordinals() {
    let foreign = frame("ignored").replace("xdr:graphicFrame", "f:graphicFrame");
    let fake_chart = frame("ignored").replace("<c:chart ", "<f:chart ");
    let root = drawing(&format!("<xdr:twoCellAnchor>{foreign}{fake_chart}<xdr:extLst>{}</xdr:extLst>{}<xdr:grpSp>{}</xdr:grpSp></xdr:twoCellAnchor>",
        frame("extension"), frame("first"), frame("grouped")));
    // A claimed chart graphic containing only a foreign chart is invalid;
    // removing that false claim leaves only the real two references.
    assert!(chart_references(&root).is_err());
    let fake_chart = fake_chart.replace(chart::CHART_NS, "urn:foreign-graphic");
    let root = drawing(&format!("<xdr:twoCellAnchor>{foreign}{fake_chart}<xdr:extLst>{}</xdr:extLst>{}<xdr:grpSp>{}</xdr:grpSp></xdr:twoCellAnchor>",
        frame("extension"), frame("first"), frame("grouped")));
    let references = chart_references(&root).unwrap();
    assert_eq!(references.iter().map(|reference| reference.relationship_id).collect::<Vec<_>>(), ["first", "grouped"]);
    assert!(references.iter().all(|reference| reference.anchor.name == "twoCellAnchor"));
}
#[test]
fn only_the_first_supported_mce_choice_or_its_fallback_is_active() {
    let root = drawing(&format!("<xdr:oneCellAnchor><mc:AlternateContent><mc:Choice Requires=\"f\">{}</mc:Choice><mc:Choice Requires=\"c\">{}</mc:Choice><mc:Fallback>{}</mc:Fallback></mc:AlternateContent></xdr:oneCellAnchor>",
        frame("unsupported"), frame("selected"), frame("fallback")));
    assert_eq!(chart_references(&root).unwrap()[0].relationship_id, "selected");
    let root = drawing(&format!("<mc:AlternateContent><mc:Choice Requires=\"f\"><xdr:oneCellAnchor>{}</xdr:oneCellAnchor></mc:Choice><mc:Fallback><xdr:oneCellAnchor>{}</xdr:oneCellAnchor></mc:Fallback></mc:AlternateContent>",
        frame("unsupported"), frame("fallback")));
    assert_eq!(chart_references(&root).unwrap()[0].relationship_id, "fallback");
}

#[test]
fn the_geometry_view_keeps_the_selected_branch_without_modifying_native_source() {
    let root = drawing(&format!("<xdr:oneCellAnchor><mc:AlternateContent><mc:Choice Requires=\"c\">{}</mc:Choice><mc:Fallback>{}</mc:Fallback></mc:AlternateContent></xdr:oneCellAnchor>",
        frame("selected"), frame("fallback")));
    let before = root.render();
    let view = active_drawing_view(&root).unwrap();
    let references = chart_references(&view).unwrap();
    assert_eq!(references.len(), 1);
    assert_eq!(references[0].relationship_id, "selected");
    assert_eq!(root.render(), before);
    assert!(before.contains("fallback"));
}
#[test]
fn strict_chart_namespaces_preserve_the_same_ordinal_and_typed_relationship() {
    let source = drawing(&format!("<xdr:absoluteAnchor>{}</xdr:absoluteAnchor>", frame("strict"))).render()
        .replace(sheet_shape::DRAWING_NS, "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing")
        .replace(sheet_shape::MAIN_NS, "http://purl.oclc.org/ooxml/drawingml/main")
        .replace(chart::CHART_NS, chart::STRICT_CHART_NS).replace(sheet_shape::REL_NS, STRICT_REL_NS);
    let root = xml::parse(&source).unwrap();
    let references = chart_references(&root).unwrap();
    assert_eq!(references[0].relationship_id, "strict");
    assert_eq!(references[0].graphic.attribute_ns("", "uri"), Some(chart::STRICT_CHART_NS));
}
#[test]
fn competing_chart_references_and_relationship_attributes_are_rejected() {
    for source in [frame("one").replace("<c:chart r:id=\"one\"/>", "<c:chart r:id=\"one\"/><c:chart r:id=\"two\"/>"),
        frame("one").replace("r:id=\"one\"", &format!("r:id=\"one\" xmlns:s=\"{STRICT_REL_NS}\" s:id=\"two\""))] {
        let root = drawing(&format!("<xdr:oneCellAnchor>{source}</xdr:oneCellAnchor>"));
        assert!(chart_references(&root).is_err());
    }
}
