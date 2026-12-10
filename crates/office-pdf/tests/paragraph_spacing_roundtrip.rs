use office_pdf::{PdfContentObjectSpec, PdfPageSpec, layout_content_records};
use serde_json::{Value, json};

fn object(id: &str, style: Value) -> PdfContentObjectSpec {
    serde_json::from_value(json!({
        "id":id,"kind":"paragraph","bounds":[0.1,0.1,0.9,0.9],"angle":0,
        "fill":null,"stroke":null,"lineWidth":1,"text":"","fontName":"Helvetica",
        "fontSize":12,"bold":false,"italic":false,"textColor":[0,0,0],
        "alignment":"left","wrap":true,"direction":"ltr",
        "body":{"kind":"paragraph","blocks":[{"id":"p","text":"A\nB","style":style,
            "textRuns":[{"start":0,"end":2,"textStyle":{"fontSize":12}},
                {"start":2,"end":3,"textStyle":{"fontSize":24}}]}]}
    }))
    .expect("valid paragraph spacing fixture")
}

#[test]
fn multipliers_use_per_line_fonts_and_exact_heights_retain_existing_native_layout() {
    let multiple = object(
        "multiple",
        json!({"lineHeight":1.5,"lineHeightMode":"multiple"}),
    );
    let legacy = object("legacy", json!({"lineHeight":24}));
    let exact = object("exact", json!({"lineHeight":24,"lineHeightMode":"exact"}));
    for (spec, height) in [(multiple, 54.0), (legacy, 48.0), (exact, 48.0)] {
        let records = layout_content_records(&spec, 300.0, 400.0).expect("native paragraph layout");
        assert_eq!(
            records.len(),
            1,
            "one durable block yields one layout record"
        );
        let actual = (records[0].bounds[3] - records[0].bounds[1]) * 400.0;
        assert!(
            (actual - height).abs() < 1e-8,
            "line steps use authored spacing: {actual} versus {height}"
        );
    }
}

#[test]
fn real_pdf_reopening_keeps_multiplier_mode_and_signed_author_distances() {
    let style = json!({"lineHeight":1.5,"lineHeightMode":"multiple","indent":12.0,
        "firstLineIndent":-6.0,"rightIndent":-3.0,"spacingBefore":-2.0,"spacingAfter":4.0});
    let spec = object("multiple", style.clone());
    let records =
        layout_content_records(&spec, 300.0, 400.0).expect("layout signed paragraph distances");
    let mut origins = std::collections::BTreeMap::new();
    for run in records[0].text_runs.as_ref().expect("native run layout") {
        for glyph in &run.glyphs {
            origins.entry(glyph.line).or_insert(glyph.origin[0]);
        }
    }
    let first = origins.values().next().expect("first line origin");
    let second = origins.values().nth(1).expect("second line origin");
    assert!(
        ((second - first) * 300.0 - 6.0).abs() < 1e-8,
        "only the first line receives its signed offset"
    );
    let mut page = PdfPageSpec::new(None, 300.0, 400.0, 0);
    page.content_objects = Some(vec![spec, object("legacy", json!({"lineHeight":18}))]);
    let bytes = office_pdf::write_pdf(None, &[page], 32 * 1024 * 1024, 4 * 1024 * 1024)
        .expect("write real native paragraphs");
    let reopened =
        office_pdf::inspect_pdf_document(&bytes, 32 * 1024 * 1024).expect("reopen real PDF");
    let multiple = reopened
        .content_objects
        .iter()
        .find(|item| item.object.id == "multiple")
        .expect("multiplier object");
    let body = serde_json::to_value(&multiple.object.body).expect("author story metadata");
    assert_eq!(
        body["blocks"][0]["style"], style,
        "native metadata keeps mode and every author distance"
    );
    let legacy = reopened
        .content_objects
        .iter()
        .find(|item| item.object.id == "legacy")
        .expect("legacy object");
    let body = serde_json::to_value(&legacy.object.body).expect("legacy metadata");
    assert!(
        body["blocks"][0]["style"].get("lineHeightMode").is_none(),
        "old exact-point authors are not assigned a new mode"
    );
}
