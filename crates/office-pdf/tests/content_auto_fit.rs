use office_pdf::{PdfContentAutoFitRequest, PdfContentObjectSpec, PdfPageSpec};
use serde_json::json;

fn paragraph(text: &str) -> PdfContentObjectSpec {
    serde_json::from_value(json!({
        "id": "paragraph", "kind": "paragraph", "bounds": [0.1, 0.1, 0.9, 0.3],
        "angle": 0, "fill": null, "stroke": null, "lineWidth": 1,
        "text": "", "fontName": "Helvetica", "fontSize": 12, "bold": false,
        "italic": false, "textColor": [0, 0, 0], "alignment": "left", "wrap": true,
        "direction": "ltr", "autoFit": "resizeShape", "autoFitMinHeight": 54,
        "body": { "kind": "paragraph", "blocks": [{ "id": "block", "text": text }] }
    }))
    .expect("valid paragraph authoring fixture")
}

fn request(maximum: f64, zoom: f64) -> PdfContentAutoFitRequest {
    serde_json::from_value(json!({ "maximumHeight": maximum, "zoom": zoom }))
        .expect("valid physical auto-fit request")
}

#[test]
fn native_fit_grows_and_shrinks_to_the_authored_minimum_with_final_record_geometry() {
    let long = (0..10).map(|_| "A").collect::<Vec<_>>().join("\n");
    let spec = paragraph(&long);
    let layout = office_pdf::layout_content_auto_fit(&spec, 200.0, 54.0, &request(400.0, 1.0))
        .expect("measure a multi-line paragraph");
    assert!(
        layout.applied_height > 54.0,
        "text grows beyond the original frame"
    );
    assert_eq!(
        layout.applied_height, layout.required_height,
        "available page space admits the complete story"
    );
    assert!(
        !layout.overflow,
        "a fitting story has no page-bottom overflow"
    );
    let expected = office_pdf::layout_content_records(&spec, 200.0, layout.applied_height)
        .expect("native layout in the final frame");
    assert_eq!(
        serde_json::to_value(&layout.records).expect("serialize preview records"),
        serde_json::to_value(&expected).expect("serialize final native records"),
        "records refer to the applied frame rather than the measuring frame"
    );
    let short = office_pdf::layout_content_auto_fit(
        &paragraph("A"),
        200.0,
        layout.applied_height,
        &request(400.0, 1.0),
    )
    .expect("measure the shortened story");
    assert_eq!(
        short.applied_height, 54.0,
        "shortening retains the insertion minimum"
    );
    assert!(
        short.required_height < 54.0,
        "minimum height is distinct from content height"
    );
}

#[test]
fn page_bottom_caps_height_and_zoom_controls_the_half_pixel_overflow_tolerance() {
    let mut spec = paragraph("A");
    spec.auto_fit_min_height = Some(0.0);
    let measured = office_pdf::layout_content_auto_fit(&spec, 200.0, 54.0, &request(400.0, 1.0))
        .expect("measure a single-line paragraph");
    let available = measured.required_height - 0.3;
    let ordinary =
        office_pdf::layout_content_auto_fit(&spec, 200.0, 54.0, &request(available, 1.0))
            .expect("cap the native frame");
    let zoomed = office_pdf::layout_content_auto_fit(&spec, 200.0, 54.0, &request(available, 4.0))
        .expect("apply tolerance at four times zoom");
    assert_eq!(
        ordinary.applied_height, available,
        "preview never grows below the page"
    );
    assert!(
        !ordinary.overflow,
        "0.3 points are below half a CSS pixel at 100%"
    );
    assert!(zoomed.overflow, "the same excess is visible at 400%");
    assert_eq!(
        ordinary.required_height, zoomed.required_height,
        "zoom changes overflow feedback without changing authoring geometry"
    );
    let mut invalid_zoom = request(available, 1.0);
    invalid_zoom.zoom = f64::NAN;
    let fallback = office_pdf::layout_content_auto_fit(&spec, 200.0, 54.0, &invalid_zoom)
        .expect("reference fallback for a non-finite zoom");
    assert_eq!(
        fallback.overflow, ordinary.overflow,
        "invalid zoom uses one times tolerance"
    );
}

#[test]
fn vertical_fit_uses_longest_explicit_column_and_keeps_native_geometry() {
    let mut vertical = paragraph("ABCDE\r\nAB");
    vertical.direction = office_pdf::PdfContentDirection::Vertical;
    let layout = office_pdf::layout_content_auto_fit(&vertical, 200.0, 54.0, &request(400.0, 1.0))
        .expect("measure upright glyphs with a column break");
    assert!(
        (layout.required_height - 78.0).abs() < 0.0001,
        "five 14.4 point advances plus the two insets determine the frame"
    );
    let records = office_pdf::layout_content_records(&vertical, 200.0, layout.applied_height)
        .expect("lay out final frame");
    assert_eq!(
        serde_json::to_value(records).expect("serialize records"),
        serde_json::to_value(layout.records).expect("serialize preview"),
        "preview and writing use the same columns"
    );
    let capped = office_pdf::layout_content_auto_fit(&vertical, 200.0, 120.0, &request(60.0, 1.0))
        .expect("limit height to page bottom");
    assert!(
        capped.overflow && capped.applied_height == 60.0,
        "only the physical page caps the requested height"
    );
    assert_eq!(
        capped.required_height, layout.required_height,
        "measurement is independent of the prior frame"
    );
}

#[test]
fn shrink_text_retains_last_line_and_authored_font_in_both_directions() {
    for vertical in [false, true] {
        let mut spec = paragraph("first\nsecond\nlast");
        spec.auto_fit = Some(office_pdf::PdfTextAutoFit::ShrinkText);
        if vertical {
            spec.direction = office_pdf::PdfContentDirection::Vertical;
        }
        let records = office_pdf::layout_content_records(&spec, 30.0, 30.0)
            .expect("shrunken layout in a fixed box");
        assert_eq!(records.len(), 1, "discard all intermediate fit records");
        let fragments = records[0].text_runs.as_deref().expect("shrunken fragments");
        assert_eq!(
            fragments.iter().filter(|run| run.end == 17).count(),
            1,
            "only the final layout contributes the last editable glyph"
        );
        assert!(
            fragments.iter().all(|run| run.font_size < spec.font_size),
            "the fixed frame uses the reduced font for every fragment"
        );
        assert_eq!(
            spec.font_size, 12.0,
            "fit scale does not modify author styles"
        );
    }
}

#[test]
fn fit_rejects_invalid_dimensions_and_modes() {
    let spec = paragraph("A");
    for (width, height, maximum) in [
        (0.0, 54.0, 400.0),
        (200.0, f64::NAN, 400.0),
        (200.0, 54.0, 0.0),
        (200.0, 54.0, 14_401.0),
    ] {
        let mut fit = request(400.0, 1.0);
        fit.maximum_height = maximum;
        assert!(
            office_pdf::layout_content_auto_fit(&spec, width, height, &fit).is_err(),
            "invalid dimensions are rejected before measuring"
        );
    }
    let mut legacy = paragraph("A");
    legacy.auto_fit = None;
    assert!(
        office_pdf::layout_content_auto_fit(&legacy, 200.0, 54.0, &request(400.0, 1.0)).is_err(),
        "an omitted legacy mode does not silently enable resizing"
    );
    legacy.auto_fit = Some(office_pdf::PdfTextAutoFit::ShrinkText);
    assert!(
        office_pdf::layout_content_auto_fit(&legacy, 200.0, 54.0, &request(400.0, 1.0)).is_err(),
        "shrinkText is not executed as resizeShape"
    );
}

#[test]
fn native_reopening_preserves_explicit_fit_fields_and_omitted_legacy_fields() {
    let current = paragraph("Native story");
    let mut legacy = paragraph("Legacy story");
    legacy.id = "legacy".into();
    legacy.auto_fit = None;
    legacy.auto_fit_min_height = None;
    let mut page = PdfPageSpec::new(None, 400.0, 600.0, 0);
    page.content_objects = Some(vec![current, legacy]);
    let bytes = office_pdf::write_pdf(None, &[page], 32 * 1024 * 1024, 4 * 1024 * 1024)
        .expect("write native paragraph metadata");
    let reopened =
        office_pdf::inspect_pdf_document(&bytes, 32 * 1024 * 1024).expect("reopen the native PDF");
    let current = reopened
        .content_objects
        .iter()
        .find(|item| item.object.id == "paragraph")
        .expect("reopened current paragraph");
    assert_eq!(
        current.object.auto_fit,
        Some(office_pdf::PdfTextAutoFit::ResizeShape),
        "the mode survives native metadata"
    );
    assert_eq!(
        current.object.auto_fit_min_height,
        Some(54.0),
        "the original minimum survives"
    );
    let legacy = reopened
        .content_objects
        .iter()
        .find(|item| item.object.id == "legacy")
        .expect("reopened legacy paragraph");
    assert!(
        legacy.object.auto_fit.is_none(),
        "legacy mode remains omitted"
    );
    assert!(
        legacy.object.auto_fit_min_height.is_none(),
        "legacy minimum remains omitted"
    );
    let saved = serde_json::to_value(&legacy.object).expect("serialize the legacy object");
    assert!(
        saved.get("autoFit").is_none(),
        "legacy snapshots do not gain a default mode"
    );
    assert!(
        saved.get("autoFitMinHeight").is_none(),
        "legacy snapshots do not gain a minimum"
    );
}
