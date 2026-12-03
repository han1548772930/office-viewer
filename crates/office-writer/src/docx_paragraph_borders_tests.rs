use std::io::{Cursor, Read};

use serde_json::{Value, json};
use zip::ZipArchive;

use super::super::source_xml;

fn native(xml: &str) -> source_xml::Element {
    source_xml::parse_xml(xml, false).expect("test native pPr has valid XML")
}

#[test]
fn divider_authored_dimensions_color_and_dash_replace_the_historical_constant() {
    for (style, native_style) in [("solid", "single"), ("dot", "dotted"), ("dash", "dashed")] {
        let model = json!({"kind":"document","blocks":[{"id":"line","type":"divider","runs":[],
            "metadata":{"documentDividerBorder":{"width":2.5,"padding":8,"color":"#a13579","style":style}}}]});
        let (bytes, _) =
            crate::export_docx_bytes(&model.to_string()).expect("authored divider exports");
        let mut archive = ZipArchive::new(Cursor::new(bytes)).expect("output is a ZIP");
        let mut xml = String::new();
        archive
            .by_name("word/document.xml")
            .expect("main part exists")
            .read_to_string(&mut xml)
            .expect("main part is UTF-8");
        let root = native(&xml);
        let border = root
            .child("body")
            .and_then(|body| body.child("p"))
            .and_then(|paragraph| paragraph.child("pPr"))
            .and_then(|ppr| ppr.child("pBdr"))
            .and_then(|borders| borders.child("bottom"))
            .expect("bottom rule is native markup");
        assert_eq!(
            border.attribute("sz"),
            Some("15"),
            "2.5 CSS px uses eighth points"
        );
        assert_eq!(
            border.attribute("space"),
            Some("6"),
            "8 CSS px uses whole points"
        );
        assert_eq!(
            border.attribute("color"),
            Some("A13579"),
            "author color survives"
        );
        assert_eq!(
            border.attribute("val"),
            Some(native_style),
            "author pattern survives"
        );
    }
}

#[test]
fn nonempty_public_paragraph_writes_all_five_native_edges_and_compound_styles() {
    let border =
        json!({"width":1.5,"padding":4,"color":{"rgb":"#123456"},"dashStyle":1,"style":"double"});
    let public = json!({"borderTop":border,"borderLeft":border,"borderBottom":border,
        "borderRight":border,"borderBetween":border});
    let block = json!({"type":"paragraph","runs":[{"text":"Author"}],
        "metadata":{"univerBodyParagraphSource":{"version":1,"paragraph":{"paragraphStyle":public}}}});
    let output = super::properties(
        "<w:pPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"/>",
        &block,
    )
    .expect("public edges map to Word");
    let parsed = native(&output);
    let edges = parsed
        .child("pBdr")
        .expect("native border container exists");
    assert_eq!(
        edges.children().count(),
        5,
        "each public edge maps exactly once"
    );
    for name in ["top", "left", "bottom", "right", "between"] {
        let edge = edges.child(name).expect("all five edges exist");
        assert_eq!(
            edge.attribute("val"),
            Some("double"),
            "compound style is native"
        );
        assert_eq!(
            edge.attribute("sz"),
            Some("9"),
            "stroke width remains the base band"
        );
    }
}

#[test]
fn an_unchanged_native_projection_preserves_unknown_border_attributes_and_theme_bindings() {
    let xml = "<w:pPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:pBdr><w:bottom w:val=\"double\" w:sz=\"9\" w:space=\"3\" w:color=\"123456\" w:themeColor=\"accent1\" w:shadow=\"1\"/></w:pBdr></w:pPr>";
    let baseline =
        json!({"width":1.5,"padding":4,"color":{"rgb":"#123456"},"dashStyle":1,"style":"double"});
    let mut block = json!({"type":"paragraph","metadata":{"source":{"details":{"sourceFormat":{"version":1}}},
        "documentParagraphBorderSource":{"version":1,"borders":{"borderBottom":baseline}},
        "univerBodyParagraphSource":{"paragraph":{"paragraphStyle":{"borderBottom":baseline}}}}});
    assert_eq!(
        super::properties(xml, &block).expect("unchanged projection writes"),
        xml,
        "no normalization may replace an unchanged native edge"
    );
    block["metadata"]["univerBodyParagraphSource"]["paragraph"]["paragraphStyle"]["borderBottom"]
        ["width"] = json!(2);
    let changed = native(&super::properties(xml, &block).expect("edited width writes"));
    let edge = changed
        .child("pBdr")
        .and_then(|ppr| ppr.child("bottom"))
        .expect("edited edge exists");
    assert_eq!(
        edge.attribute("shadow"),
        Some("1"),
        "unknown author attributes remain"
    );
    assert_eq!(
        edge.attribute("themeColor"),
        Some("accent1"),
        "width edits preserve theme binding"
    );
    assert_eq!(
        edge.attribute("sz"),
        Some("12"),
        "only the edited width changes"
    );
}

#[test]
fn explicit_zero_or_null_suppresses_inherited_edges_and_invalid_input_is_rejected() {
    let xml = "<w:pPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:pBdr><w:top w:val=\"single\"/><w:bottom w:val=\"single\"/></w:pBdr></w:pPr>";
    for value in [Value::Null, json!({"width":0})] {
        let block = json!({"type":"paragraph","metadata":{"univerBodyParagraphSource":{"paragraph":{"paragraphStyle":{"borderBottom":value}}}}});
        let output = native(&super::properties(xml, &block).expect("explicit clear writes"));
        let borders = output.child("pBdr").expect("border container remains");
        assert_eq!(
            borders
                .child("bottom")
                .and_then(|edge| edge.attribute("val")),
            Some("nil"),
            "clear overrides native inheritance"
        );
        assert_eq!(
            borders.child("top").and_then(|edge| edge.attribute("val")),
            Some("single"),
            "unrelated edges remain"
        );
    }
    for value in [
        json!({"width":-1}),
        json!({"padding":100}),
        json!({"dashStyle":99}),
        json!({"color":"bad"}),
    ] {
        let block = json!({"type":"paragraph","metadata":{"univerBodyParagraphSource":{"paragraph":{"paragraphStyle":{"borderBottom":value}}}}});
        assert!(
            super::properties(xml, &block).is_err(),
            "invalid authored border is rejected"
        );
    }
}
