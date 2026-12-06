use crate::conditional_format_xml as xml;

use super::{DRAWING_NS, chart_frame, chart_frames, child, identity};
use crate::sheet_shape::MAIN_NS;

fn anchor(width: u32, height: u32) -> xml::Element {
    xml::parse(&format!(
        "<xdr:absoluteAnchor xmlns:xdr=\"{DRAWING_NS}\" xmlns:a=\"{MAIN_NS}\" \
         xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">\
         <xdr:pos x=\"95250\" y=\"190500\"/><xdr:ext cx=\"{width}\" cy=\"{height}\"/>\
         <xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id=\"2\"/>\
         </xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/>\
         <a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData>\
         <c:chart/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:absoluteAnchor>"
    ))
    .expect("valid native Excel anchor")
}

#[test]
fn zero_local_excel_chart_frame_uses_its_actual_absolute_anchor_extent() {
    let source = anchor(952500, 1905000);
    let original = source.render();
    let frames = chart_frames(&source).expect("real Excel zero local extent");
    assert_eq!(frames.len(), 1, "one actual chart frame");
    let (id, frame) = &frames[0];
    assert_eq!(*id, 2, "preserve native drawing identity");
    assert_eq!(frame.width, 100.0, "anchor width in CSS pixels");
    assert_eq!(frame.height, 200.0, "anchor height in CSS pixels");
    assert_eq!(frame.matrix.e, 10.0, "anchor x is applied exactly once");
    assert_eq!(frame.matrix.f, 20.0, "anchor y is applied exactly once");
    assert_eq!(
        source.render(),
        original,
        "reading must not rewrite native XML"
    );
}

#[test]
fn zero_frames_without_a_positive_absolute_owner_remain_invalid() {
    let source = anchor(0, 1905000);
    assert!(
        chart_frames(&source).is_err(),
        "an invalid anchor must not invent a size"
    );
    let frame = child(&source, "graphicFrame").expect("chart child");
    assert!(
        chart_frame(frame, &identity(), None).is_err(),
        "grouped children need their own size"
    );
}
