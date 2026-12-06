//! Unrun contracts for external themes, local maps and marker ownership.
use super::*;
use super::super::{read, read_with_theme_xml};

fn line(chart_ns: &str, drawing_ns: &str, map: &str, series: &str) -> String {
    format!("<c:chartSpace xmlns:c=\"{chart_ns}\" xmlns:a=\"{drawing_ns}\" xmlns:x=\"urn:foreign\">{map}<c:chart><c:plotArea><c:lineChart><c:ser><c:idx val=\"4\"/><c:order val=\"0\"/>{series}<c:cat><c:strRef><c:f>'Data'!$A$2:$A$3</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'Data'!$B$2:$B$3</c:f></c:numRef></c:val></c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>")
}

#[test]
fn local_color_map_resolves_swaps_once_and_keeps_the_original_source() {
    let base = HashMap::from([("accent1".into(), "#ff0000".into()), ("accent2".into(), "#0000ff".into()), ("dk1".into(), "#101010".into())]);
    for (chart_ns, drawing_ns) in [(chart_xml::CHART_NS, chart_xml::DRAWING_NS), (super::super::STRICT_CHART_NS, drawingml_color::STRICT_DRAWING_NS)] {
        let source = line(chart_ns, drawing_ns, "<x:clrMapOvr accent1=\"dk1\"/><c:clrMapOvr accent1=\"accent2\" accent2=\"accent1\" tx1=\"accent2\"/>",
            "<c:marker><c:symbol val=\"circle\"/><c:spPr><a:solidFill><a:schemeClr val=\"accent1\"><a:alpha val=\"50000\"/></a:schemeClr></a:solidFill><a:ln><a:solidFill><a:schemeClr val=\"accent2\"/></a:solidFill></a:ln></c:spPr></c:marker>");
        let payload = read(0, &source, &base).unwrap().payload;
        let marker = payload.series[0].options.as_ref().unwrap().point.as_ref().unwrap();
        assert_eq!(marker.color.as_deref(), Some("rgba(0, 0, 255, 0.5)"));
        assert_eq!(marker.border.as_ref().unwrap().color.as_deref(), Some("#ff0000"));
        assert_eq!(payload.office_source.as_deref(), Some(source.as_str()));
        assert!(payload.unsupported_reasons.is_empty());
    }
    assert_eq!(base["accent1"], "#ff0000", "one chart must not remap another chart's theme");
}

#[test]
fn unavailable_mapped_slot_has_a_diagnostic_instead_of_default_alias_paint() {
    let source = line(chart_xml::CHART_NS, chart_xml::DRAWING_NS, "<c:clrMapOvr tx1=\"accent6\"/>",
        "<c:marker><c:spPr><a:solidFill><a:schemeClr val=\"tx1\"/></a:solidFill></c:spPr></c:marker>");
    let payload = read(0, &source, &HashMap::from([("dk1".into(), "#000000".into())])).unwrap().payload;
    assert!(payload.series[0].options.as_ref().unwrap().point.as_ref().unwrap().color.is_none());
    assert!(payload.unsupported_reasons.iter().any(|reason| reason.contains("CHART_NATIVE_COLOR_UNRESOLVED")));
    assert_eq!(payload.office_source.as_deref(), Some(source.as_str()));
}

#[test]
fn theme_slot_transform_and_theme_override_are_real_color_sources() {
    let theme = format!("<a:theme xmlns:a=\"{}\"><a:themeElements><a:clrScheme name=\"Custom\"><a:accent1><a:srgbClr val=\"ff0000\"><a:shade val=\"50000\"/></a:srgbClr></a:accent1><a:accent2><a:sysClr val=\"windowText\" lastClr=\"336699\"/></a:accent2></a:clrScheme></a:themeElements></a:theme>", chart_xml::DRAWING_NS);
    let source = line(chart_xml::CHART_NS, chart_xml::DRAWING_NS, "", "<c:marker><c:spPr><a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill></c:spPr></c:marker>");
    let payload = read_with_theme_xml(0, &source, Some(&theme), None).unwrap().payload;
    assert_eq!(payload.series[0].options.as_ref().unwrap().point.as_ref().unwrap().color.as_deref(), Some("#800000"));
    let local = format!("<a:themeOverride xmlns:a=\"{}\"><a:clrScheme name=\"Chart\"><a:accent1><a:prstClr val=\"blue\"/></a:accent1></a:clrScheme></a:themeOverride>", drawingml_color::STRICT_DRAWING_NS);
    let payload = read_with_theme_xml(0, &source, Some(&theme), Some(&local)).unwrap().payload;
    assert_eq!(payload.series[0].options.as_ref().unwrap().point.as_ref().unwrap().color.as_deref(), Some("#0000ff"));
}

#[test]
fn hollow_single_point_marker_keeps_its_independent_stroke() {
    let source = line(chart_xml::CHART_NS, chart_xml::DRAWING_NS, "", "<c:dPt><c:idx val=\"1\"/><c:marker><c:symbol val=\"diamond\"/><c:size val=\"12\"/><c:spPr><a:noFill/><a:ln w=\"19050\"><a:solidFill><a:srgbClr val=\"009900\"/></a:solidFill></a:ln></c:spPr></c:marker></c:dPt>");
    let payload = read(0, &source, &HashMap::new()).unwrap().payload;
    let point = &payload.series[0].options.as_ref().unwrap().data_points[&1];
    assert_eq!(point.color.as_ref().and_then(office_io_common::chart_color::ChartColor::as_solid), Some("transparent"));
    assert_eq!(point.shape.as_deref(), Some("diamond"));
    assert_eq!(point.size, Some(16.0));
    assert_eq!(point.border.as_ref().unwrap().color.as_deref(), Some("#009900"));
    assert_eq!(point.border.as_ref().unwrap().width, Some(2.0));
}
