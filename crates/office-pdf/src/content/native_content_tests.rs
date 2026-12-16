use std::collections::BTreeSet;

use lopdf::{Dictionary, Document, Object, ObjectId, Stream, dictionary};

use super::{NativeTarget, read_page};
use crate::content::content_objects;
use crate::content::content_objects::PdfContentObjectKind;
use crate::content::native_fonts::NativeFonts;
use crate::content::text_edit;
use crate::document::document_info;
use crate::document::page_tree;
use crate::document::page_tree::PdfPageSpec;

const SOURCE: &[u8] =
    include_bytes!("../../../../tests/fixtures/pdf-native-import-editing/native-import.pdf");
const MEMORY: usize = 64 * 1024 * 1024;

fn fixture() -> (Document, Vec<ObjectId>) {
    let document = page_tree::load_pdf(SOURCE, MEMORY).expect("ordinary third-party PDF fixture");
    let pages = page_tree::source_pages(
        &document,
        page_tree::page_root(&document).expect("page root"),
    )
    .expect("ordered source pages");
    (document, pages)
}

fn targets(document: &Document, page: ObjectId) -> Vec<NativeTarget> {
    read_page(document, page, None, MEMORY, &mut NativeFonts::new(MEMORY))
        .expect("native operation targets")
}

fn plans(document: &Document, pages: &[ObjectId]) -> Vec<PdfPageSpec> {
    pages
        .iter()
        .enumerate()
        .map(|(index, &page)| {
            let geometry = page_tree::page_geometry(document, page).expect("physical source frame");
            let objects = targets(document, page)
                .into_iter()
                .map(|target| target.object)
                .collect::<Vec<_>>();
            let mut plan = PdfPageSpec::new(
                Some(index),
                geometry.width,
                geometry.height,
                geometry.rotation,
            );
            plan.source_content_object_ids =
                Some(objects.iter().map(|object| object.id.clone()).collect());
            plan.content_objects = Some(objects);
            plan
        })
        .collect()
}

fn write_objects(document: &mut Document, pages: &[ObjectId], plans: &[PdfPageSpec]) {
    content_objects::write_content_objects_with_images(document, pages, plans, &[], &[], MEMORY)
        .expect("atomic source suppression and editable object write");
}

#[test]
fn clip_and_optional_content_span_streams_independently_of_graphics_state() {
    let (mut document, pages) = fixture();
    let page = pages[0];
    let mut streams = Vec::new();
    for source in [
        "q 2 1 4 6 re W*\n",
        "n 0 0 8 8 re f /OC /Hidden BDC Q /Span BMC\n",
        "0 0 8 8 re f EMC 0 0 8 8 re f EMC 6 2 1 1 re f\n",
    ] {
        let stream = document.add_object(Stream::new(Dictionary::new(), source.as_bytes().to_vec()));
        streams.push(lopdf::Object::Reference(stream));
    }
    let dictionary = document.get_dictionary_mut(page).unwrap();
    dictionary.set("Contents", lopdf::Object::Array(streams));
    dictionary.set("CropBox", lopdf::Object::Array(vec![0.into(), 0.into(), 8.into(), 8.into()]));
    let (_, _, paint) = super::read_page_with_paint(
        &document, page, None, MEMORY, &mut NativeFonts::new(MEMORY),
    ).unwrap();
    assert_eq!(paint, Some([0.25, 0.125, 0.875, 0.875]));
}

#[test]
fn reused_images_preserve_per_invocation_opacity_and_state_restore() {
    let (mut document, pages) = fixture();
    let content = document.add_object(Stream::new(
        Dictionary::new(),
        b"q 60 0 0 40 42 326 cm /Special gs /Im1 Do /Normal gs /Im1 Do /Fade gs /Im1 Do Q q 60 0 0 40 42 226 cm /Im1 Do Q".to_vec(),
    ));
    let page = document.get_dictionary_mut(pages[0]).expect("source page");
    page.set("Contents", content);
    page.get_mut(b"Resources")
        .and_then(|value| value.as_dict_mut())
        .expect("page resources")
        .set("ExtGState", dictionary! {
            "Special" => dictionary! { "BM" => "Multiply", "SMask" => dictionary! { "S" => "Alpha" } },
            "Normal" => dictionary! { "BM" => vec![Object::Name(b"Normal".to_vec())] },
            "Fade" => dictionary! { "SMask" => "None", "ca" => 0.25_f32 }
        });
    let images: Vec<_> = targets(&document, pages[0])
        .into_iter()
        .filter_map(|target| target.object.image)
        .collect();
    assert_eq!(images.len(), 2, "both invocations are editable");
    assert_eq!(images[0].asset_id, images[1].asset_id, "retain one source image");
    assert_eq!(images[0].opacity, Some(0.25), "preserve the graphics-state alpha");
    assert_eq!(images[1].opacity, None, "Q restores opaque drawing");
}

#[test]
fn source_metrics_override_font_name_and_survive_resize() {
    let (mut document, pages) = fixture();
    let stream = document.add_object(Stream::new(
        Dictionary::new(),
        b"BT /F1 20 Tf 1 0 0 1 42 458 Tm (AA) Tj ET".to_vec(),
    ));
    document.get_dictionary_mut(pages[0]).unwrap().set("Contents", stream);
    for (width, ascent) in [(375, 660), (850, 800)] {
        let font = document.get_dictionary_mut((5, 0)).unwrap();
        font.set("FirstChar", 65);
        font.set("LastChar", 65);
        font.set("Widths", vec![Object::Integer(width)]);
        font.set("FontDescriptor", dictionary! {
            "Type" => "FontDescriptor", "FontName" => "Helvetica", "Flags" => 32,
            "Ascent" => ascent, "Descent" => -200
        });
        let mut object = targets(&document, pages[0]).remove(0).object;
        let expected = width as f64 * 0.02;
        assert!(((object.bounds[2] - object.bounds[0]) * 360. - expected * 2.).abs() < 1e-4);
        object.body = Some(serde_json::from_value(serde_json::json!({
            "kind":"paragraph", "blocks":[{"id":"text","text":"AA"}]
        })).unwrap());
        for extra in [0., 12.] {
            let w = expected * 2. + extra;
            let h = (ascent as f64 + 200.) * 0.02 + extra;
            let records = crate::content::structured_layout::layout_content_records(&object, w, h).unwrap();
            let glyphs = &records[0].text_runs.as_ref().unwrap()[0].glyphs;
            assert_eq!(glyphs.len(), 2);
            assert!(glyphs[0].origin[0].abs() < 1e-6);
            assert!((glyphs[0].origin[1] * h - ascent as f64 * 0.02).abs() < 1e-4);
            assert!((glyphs[1].origin[0] * w - expected).abs() < 1e-4);
            assert!((glyphs[1].trailing[0] * w - 2. * expected).abs() < 1e-4);
        }
    }
}

#[test]
fn ordinary_text_images_and_each_painted_form_have_independent_targets() {
    let (document, pages) = fixture();
    for (index, &page) in pages.iter().enumerate() {
        let objects = targets(&document, page);
        assert_eq!(
            objects.len(),
            7,
            "root text and images plus two independent Form instances"
        );
        let shared = objects
            .iter()
            .filter(|target| target.object.text == "Shared form text")
            .collect::<Vec<_>>();
        assert_eq!(
            shared.len(),
            2,
            "both paints of the shared Form are editable"
        );
        assert_ne!(
            shared[0].object.id, shared[1].object.id,
            "the source operation path includes its paint instance"
        );
        assert_ne!(
            shared[0].object.bounds, shared[1].object.bounds,
            "each instance has its own transformed geometry"
        );
        let first = objects
            .iter()
            .find(|target| target.object.text == format!("Native Tj page {}", index + 1))
            .expect("native root Tj text");
        assert!(
            (first.object.font_size - 18.0).abs() < 1e-9,
            "font size stays in physical PDF points"
        );
        assert_eq!(
            first.object.basis_rotation,
            Some(if index == 0 { 0 } else { 90 }),
            "page rotation belongs to target geometry"
        );
    }
}

#[test]
fn joined_text_keeps_one_source_identity_when_rotated_and_deleted() {
    let (mut document, pages) = fixture();
    let page = pages[0];
    let stream = document.add_object(Stream::new(
        Dictionary::new(),
        b"BT /F1 18 Tf 1 0 0 1 42 458 Tm (Alpha ) Tj (Beta) Tj ET\n".to_vec(),
    ));
    document
        .get_dictionary_mut(page)
        .expect("first source page")
        .set("Contents", stream);
    let original = targets(&document, page);
    assert_eq!(
        original.len(),
        1,
        "one line made from adjacent text-showing operators"
    );
    let id = &original[0].object.id;
    for rotation in [90, 180, 270] {
        document
            .get_dictionary_mut(page)
            .expect("first source page")
            .set("Rotate", rotation);
        let rotated = targets(&document, page);
        assert_eq!(
            rotated.len(),
            1,
            "rotating the view keeps both operations in one record"
        );
        assert_eq!(&rotated[0].object.id, id);
        assert_eq!(rotated[0].object.text, "Alpha Beta");
    }
    document
        .get_dictionary_mut(page)
        .expect("first source page")
        .set("Rotate", 0);
    let mut plan = plans(&document, &pages);
    plan[0].rotation = 90;
    plan[0].content_objects = Some(Vec::new());
    let source = page_tree::serialize(&mut document, MEMORY).expect("source with split text shows");
    let written = page_tree::write_pdf(Some(&source), &plan, MEMORY, MEMORY)
        .expect("rotate and delete the only target");
    let reopened = page_tree::load_pdf(&written, MEMORY).expect("reopen rotated result");
    let first = page_tree::source_pages(
        &reopened,
        page_tree::page_root(&reopened).expect("page tree"),
    )
    .expect("source order")[0];
    assert!(
        targets(&reopened, first).is_empty(),
        "deletion suppresses both original operators"
    );
}

#[test]
fn unchanged_full_object_plan_keeps_source_streams_and_has_no_author_layer() {
    let (mut document, pages) = fixture();
    let before = pages
        .iter()
        .map(|&page| document.get_page_content_with_limit(page, 16 * 1024 * 1024).expect("source content"))
        .collect::<Vec<_>>();
    let plans = plans(&document, &pages);
    write_objects(&mut document, &pages, &plans);
    for (&page, before) in pages.iter().zip(before) {
        assert_eq!(
            document.get_page_content_with_limit(page, 16 * 1024 * 1024).expect("retained content"),
            before,
            "an untouched source is not materialized"
        );
        assert!(
            !document
                .get_dictionary(page)
                .expect("page")
                .has(b"OfficeViewerObjects"),
            "opening or cancelling does not create an author layer"
        );
    }
}

#[test]
fn suppressing_one_form_text_clones_only_that_paint_and_keeps_other_ids() {
    let (mut document, pages) = fixture();
    let original_form = document
        .get_object((7, 0))
        .expect("shared Form")
        .as_stream()
        .expect("Form stream")
        .content
        .clone();
    let other_page = document
        .get_page_content_with_limit(pages[1], 16 * 1024 * 1024)
        .expect("other page source");
    let before = targets(&document, pages[0]);
    let selected = before
        .iter()
        .find(|target| target.object.text == "Shared form text")
        .expect("first Form text")
        .object
        .id
        .clone();
    let retained = before
        .iter()
        .filter(|target| target.object.id != selected)
        .map(|target| target.object.id.clone())
        .collect::<BTreeSet<_>>();
    content_objects::exclude_native_text_sources(
        &mut document,
        pages[0],
        &[selected.clone()],
        MEMORY,
    )
    .expect("page-local text suppression");
    let after = targets(&document, pages[0]);
    assert_eq!(
        after
            .iter()
            .map(|target| target.object.id.clone())
            .collect::<BTreeSet<_>>(),
        retained,
        "remaining paths survive inserted/replaced operations"
    );
    assert_eq!(
        after
            .iter()
            .filter(|target| target.object.text == "Shared form text")
            .count(),
        1,
        "only the selected paint loses its source string"
    );
    assert_eq!(
        document
            .get_object((7, 0))
            .expect("original Form")
            .as_stream()
            .expect("Form")
            .content,
        original_form,
        "the shared resource is never overwritten"
    );
    assert_eq!(
        document
            .get_page_content_with_limit(pages[1], 16 * 1024 * 1024)
            .expect("unchanged other page"),
        other_page,
        "other pages retain their shared stream"
    );
    assert!(
        !after.iter().any(|target| target.object.id == selected),
        "suppressed target no longer paints native text"
    );
}

#[test]
fn editing_one_native_text_suppresses_it_and_survives_native_save_reopen() {
    let (mut document, pages) = fixture();
    let mut plans = plans(&document, &pages);
    let objects = plans[0].content_objects.as_mut().expect("full object plan");
    let selected = objects
        .iter_mut()
        .find(|object| object.text == "Native Tj page 1")
        .expect("editable native text");
    let id = selected.id.clone();
    selected.text = "Edited source".into();
    let metrics = selected.native_metrics.clone();
    write_objects(&mut document, &pages, &plans);
    assert!(
        !targets(&document, pages[0])
            .iter()
            .any(|target| target.object.id == id),
        "old source string is suppressed rather than covered"
    );
    let bytes = page_tree::serialize(&mut document, MEMORY).expect("native PDF serialization");
    let reopened = document_info::inspect_pdf_document(&bytes, MEMORY).expect("native reopen");
    let saved = reopened.content_objects.iter().find(|entry| entry.object.id == id).unwrap();
    assert_eq!(saved.object.native_metrics, metrics);
    assert!(
        reopened
            .content_objects
            .iter()
            .any(|entry| entry.object.id == id && entry.object.text == "Edited source"),
        "the same semantic object survives native save/reopen"
    );
    assert_eq!(
        reopened
            .content_objects
            .iter()
            .filter(|entry| entry.object.text == "Native Tj page 2")
            .count(),
        1,
        "unrelated source text stays native"
    );
}

#[test]
fn replacing_terminal_shows_preserves_only_real_leading_spaces_on_reopen() {
    for (show, replacement) in [
        ("(Alpha alpha) Tj", "Alpha_alpha"),
        ("[(Alpha ) 20 (alpha)] TJ", " Omega"),
        ("(Alpha ) Tj (alpha) Tj", "Omega alpha"),
    ] {
        let (mut document, pages) = fixture();
        let stream = document.add_object(Stream::new(
            Dictionary::new(),
            format!("BT /F1 18 Tf 36 240 Td {show} ET").into_bytes(),
        ));
        document
            .get_dictionary_mut(pages[0])
            .expect("page")
            .set("Contents", stream);
        let mut plans = plans(&document, &pages);
        let objects = plans[0].content_objects.as_mut().expect("native objects");
        assert_eq!(objects.len(), 1, "{show}");
        assert_eq!(objects[0].text, "Alpha alpha");
        let id = objects[0].id.clone();
        objects[0].text = replacement.into();
        write_objects(&mut document, &pages, &plans);
        let bytes = page_tree::serialize(&mut document, MEMORY).expect("serialize");
        let reopened = document_info::inspect_pdf_document(&bytes, MEMORY).expect("native reopen");
        let saved = reopened
            .content_objects
            .iter()
            .find(|entry| entry.object.id == id)
            .expect("original identity");
        assert_eq!(saved.object.text, replacement);
        let spans = crate::read_pdf_text(bytes, crate::PdfSearchPage::new(0, 0), MEMORY, MEMORY)
            .expect("extract displayed text");
        let text = spans
            .iter()
            .map(|span| span.text.as_str())
            .collect::<String>();
        assert_eq!(text, replacement, "{show}");
    }
}

#[test]
fn suppressing_the_last_show_in_one_stream_keeps_the_next_stream_positioned() {
    let (mut document, pages) = fixture();
    let streams = [
        "BT /F1 18 Tf 36 240 Td [(Alpha) -25 (Beta)] TJ",
        "[-1000] TJ (Following) Tj ET",
    ]
    .map(|source| {
        Object::Reference(
            document.add_object(Stream::new(Dictionary::new(), source.as_bytes().to_vec())),
        )
    });
    document
        .get_dictionary_mut(pages[0])
        .expect("page")
        .set("Contents", streams.to_vec());
    let before = targets(&document, pages[0]);
    assert_eq!(before.len(), 2);
    assert_eq!(before[0].object.text, "AlphaBeta");
    assert_eq!(before[1].object.text, "Following");
    content_objects::exclude_native_text_sources(
        &mut document,
        pages[0],
        std::slice::from_ref(&before[0].object.id),
        MEMORY,
    )
    .expect("suppress only the first show");
    let bytes = page_tree::serialize(&mut document, MEMORY).expect("serialize");
    let reopened = page_tree::load_pdf(&bytes, MEMORY).expect("native reopen");
    let after = targets(&reopened, pages[0]);
    assert_eq!(after.len(), 1);
    assert!(super::same_object(&before[1].object, &after[0].object));
}

#[test]
fn edits_share_one_marked_copy_of_a_native_image() {
    let (mut document, pages) = fixture();
    let mut plans = plans(&document, &pages);
    for plan in &mut plans {
        let image = plan
            .content_objects
            .as_mut()
            .expect("native page objects")
            .iter_mut()
            .find_map(|object| object.image.as_mut())
            .expect("each page paints the same image");
        image.opacity = Some(0.5);
    }
    write_objects(&mut document, &pages, &plans);
    let original = document
        .get_object((6, 0))
        .expect("original image")
        .as_stream()
        .expect("image stream");
    assert!(
        !original.dict.has(b"OfficeViewerImage"),
        "the other Form instances still use the unmarked original"
    );
    let mut copies = document
        .objects
        .values()
        .filter_map(|object| object.as_stream().ok())
        .filter(|stream| stream.dict.has(b"OfficeViewerImage"));
    let copy = copies.next().expect("promoted image resource");
    assert_eq!(copy.content, original.content, "preserve encoded pixels");
    assert!(copies.next().is_none(), "share the copy across both pages");
}

#[test]
fn deleting_one_native_image_keeps_shared_image_bytes_and_other_paints() {
    let (mut document, pages) = fixture();
    let image_bytes = document
        .get_object((6, 0))
        .expect("shared image")
        .as_stream()
        .expect("image stream")
        .content
        .clone();
    let mut plans = plans(&document, &pages);
    let objects = plans[0].content_objects.as_mut().expect("full object plan");
    let selected = objects
        .iter()
        .find(|object| object.kind == PdfContentObjectKind::Image)
        .expect("native image target")
        .id
        .clone();
    objects.retain(|object| object.id != selected);
    write_objects(&mut document, &pages, &plans);
    assert_eq!(
        targets(&document, pages[0])
            .iter()
            .filter(|target| target.object.kind == PdfContentObjectKind::Image)
            .count(),
        2,
        "only one of the three paints is removed"
    );
    assert_eq!(
        targets(&document, pages[1])
            .iter()
            .filter(|target| target.object.kind == PdfContentObjectKind::Image)
            .count(),
        3,
        "other-page paint instances stay intact"
    );
    assert_eq!(
        document
            .get_object((6, 0))
            .expect("retained image")
            .as_stream()
            .expect("image")
            .content,
        image_bytes,
        "native media bytes are preserved exactly"
    );
}

#[test]
fn replacement_counts_native_records_once_including_repeated_forms() {
    let (document, pages) = fixture();
    let source = targets(&document, pages[0]);
    let request: text_edit::PageTextEditRequest = serde_json::from_value(serde_json::json!({
        "sourceIndex": 0,
        "edits": [{"query": "Shared form text", "replacement": "Replaced", "matchCase": true, "wholeWord": false}],
        "objects": source.iter().filter(|target| target.object.kind == PdfContentObjectKind::Text)
            .map(|target| serde_json::json!({"id": target.object.id, "text": target.object.text})).collect::<Vec<_>>(),
        "sourceContentObjectIds": source.iter().filter(|target| target.object.kind == PdfContentObjectKind::Text)
            .map(|target| target.object.id.clone()).collect::<Vec<_>>()
    })).expect("typed replacement request");
    let result = serde_json::to_value(
        text_edit::validate_text_edits(Some(SOURCE), &[request], MEMORY)
            .expect("replacement validation"),
    )
    .expect("replacement result DTO");
    assert_eq!(
        result[0]["count"], 0,
        "represented source strings are excluded from the raw stream count"
    );
    let objects = result[0]["objects"]
        .as_array()
        .expect("semantic replacements");
    assert_eq!(
        objects.len(),
        2,
        "both independent Form records are replaced once"
    );
    assert!(
        objects
            .iter()
            .all(|object| object["count"] == 1 && object["text"] == "Replaced"),
        "per-record replacement count and text agree"
    );
}

#[test]
fn ordinal_spanning_two_shows_routes_only_the_exact_live_object() {
    let (mut document, pages) = fixture();
    let stream = document.add_object(Stream::new(Dictionary::new(),
        b"BT /F1 12 Tf 40 400 Td (Hello He) Tj [(l) (lo)] TJ ET".to_vec()));
    document.get_dictionary_mut(pages[0]).unwrap().set("Contents", stream);
    let source = targets(&document, pages[0]).into_iter()
        .find(|target| target.object.text == "Hello Hello").unwrap();
    let bytes = page_tree::serialize(&mut document, MEMORY).unwrap();
    for (text, protected, joined) in [
        ("Hello Hello", false, true), ("Hello Hello", true, true),
        ("Hello Hello", false, false), ("Edited Hello", false, true),
    ] {
        let request: text_edit::PageTextEditRequest = serde_json::from_value(serde_json::json!({
            "sourceIndex": 0,
            "edits": [{"query":"Hello", "replacement":"新", "matchCase":true,
                "wholeWord":true, "occurrence":1, "joinAdjacentShows":joined}],
            "objects": [{"id":"1", "text":text, "sourceObjectId":source.object.id}],
            "protectedSourceIds": if protected { vec![&source.object.id] } else { Vec::new() },
        })).unwrap();
        let result = serde_json::to_value(
            text_edit::validate_text_edits(Some(&bytes), &[request], MEMORY).unwrap(),
        ).unwrap();
        assert_eq!(result[0]["count"], 0);
        if joined && !protected && text == "Hello Hello" {
            assert_eq!(result[0]["objects"], serde_json::json!([{
                "id":"1", "text":"Hello 新", "count":1, "edits":[{"start":6,"end":11,"text":"新"}]
            }]));
        } else {
            assert_eq!(result[0]["objects"], serde_json::json!([]));
        }
    }
}

#[test]
fn ordinal_in_second_draw_preserves_the_first_identical_text_and_rejects_stale_records() {
    let (mut document, pages) = fixture();
    let stream = document.add_object(Stream::new(Dictionary::new(),
        b"BT /F1 12 Tf 40 400 Td (Hello) Tj [(Hel) (lo)] TJ ET".to_vec()));
    document.get_dictionary_mut(pages[0]).unwrap().set("Contents", stream);
    let source = targets(&document, pages[0]).into_iter().find(|t| t.object.text == "HelloHello").unwrap();
    let mut bytes = Vec::new();
    document.save_to(&mut bytes).unwrap();
    for text in ["HelloHello", "EditedHello"] {
        let request: text_edit::PageTextEditRequest = serde_json::from_value(serde_json::json!({
            "sourceIndex": 0,
            "edits": [{"query":"Hello", "replacement":"新", "matchCase":true, "wholeWord":false, "occurrence":1}],
            "objects": [{"id":"1", "text":text, "sourceObjectId":source.object.id}],
        })).unwrap();
        let result = serde_json::to_value(text_edit::validate_text_edits(Some(&bytes), &[request], MEMORY).unwrap()).unwrap();
        assert_eq!(result[0]["count"], 0);
        if text == "HelloHello" {
            assert_eq!(result[0]["objects"], serde_json::json!([{
                "id":"1", "text":"Hello新", "count":1, "edits":[{"start":5,"end":10,"text":"新"}]
            }]));
        } else {
            assert_eq!(result[0]["objects"], serde_json::json!([]));
        }
    }
}

#[test]
fn ordinal_replacement_targets_the_exact_showing_operation_and_can_use_new_glyphs() {
    let (document, pages) = fixture();
    let objects: Vec<_> = targets(&document, pages[0]).into_iter()
        .filter(|target| target.object.kind == PdfContentObjectKind::Text)
        .enumerate()
        .map(|(index, target)| serde_json::json!({"id": index.to_string(), "text": target.object.text, "sourceObjectId": target.object.id}))
        .collect();
    let request: text_edit::PageTextEditRequest = serde_json::from_value(serde_json::json!({
        "sourceIndex":0,
        "edits":[{"query":"Native", "replacement":"修订", "matchCase":true, "wholeWord":false, "occurrence":1}],
        "objects":objects,
    })).expect("typed source target request");
    let result = serde_json::to_value(
        text_edit::validate_text_edits(Some(SOURCE), &[request], MEMORY)
            .expect("ordinal reaches the author writer without re-encoding the original font"),
    )
    .expect("replacement DTO");
    assert_eq!(
        result[0]["count"], 0,
        "no legacy raw edit is needed for this target"
    );
    assert_eq!(
        result[0]["objects"],
        serde_json::json!([{
            "id":"1", "text":"修订 TJ page 1", "count":1, "edits":[{"start":0, "end":6, "text":"修订"}],
        }])
    );
}

#[test]
fn legacy_raw_edits_refresh_the_object_view_and_replay_before_the_new_object_plan() {
    let (mut document, pages) = fixture();
    let before = targets(&document, pages[0]);
    let first_id = before
        .iter()
        .find(|target| target.object.text == "Native Tj page 1")
        .expect("first source string")
        .object
        .id
        .clone();
    let request: text_edit::PageTextEditRequest = serde_json::from_value(serde_json::json!({
        "sourceIndex":0, "textEditsBeforeObjects":1, "includeSourceContentObjects":true,
        "edits":[{"query":"Native Tj", "replacement":"Prior raw", "matchCase":true, "wholeWord":false, "expectedCount":1}],
    })).expect("typed legacy restore request");
    let inspection = serde_json::to_value(
        text_edit::validate_text_edits(Some(SOURCE), &[request], MEMORY)
            .expect("legacy edits replay against the original source"),
    )
    .expect("source objects DTO");
    let refreshed = inspection[0]["sourceContentObjects"]
        .as_array()
        .expect("refreshed source catalog");
    assert!(
        refreshed
            .iter()
            .any(|target| target["id"] == first_id && target["text"] == "Prior raw page 1"),
        "raw replacements keep the editable target's identity and refresh its text"
    );
    let mixed: text_edit::PageTextEditRequest = serde_json::from_value(serde_json::json!({
        "sourceIndex":0, "textEditsBeforeObjects":1, "includeSourceContentObjects":true,
        "sourceContentObjectIds":[first_id],
        "edits":[
            {"query":"Native Tj", "replacement":"Prior raw", "matchCase":true, "wholeWord":false, "expectedCount":1},
            {"query":"page", "replacement":"leaf", "matchCase":true, "wholeWord":false, "expectedCount":1, "unmanagedSourceOnly":true}
        ],
    })).expect("legacy prefix and scoped suffix");
    let mixed = serde_json::to_value(
        text_edit::validate_text_edits(Some(SOURCE), &[mixed], MEMORY)
            .expect("scoped raw edit can replay beside a restored source catalog"),
    )
    .expect("source objects DTO");
    assert!(
        mixed[0]["sourceContentObjects"]
            .as_array()
            .expect("refreshed source catalog")
            .iter()
            .any(|target| target["id"] == first_id && target["text"] == "Prior raw page 1"),
        "the scoped suffix does not reset the managed target to its old source text"
    );

    let mut legacy =
        text_edit::PdfTextEdit::new("Native Tj".into(), "Prior raw".into(), true, false);
    legacy.expected_count = Some(1);
    text_edit::apply_text_edits(
        &mut document,
        pages[0],
        std::slice::from_ref(&legacy),
        MEMORY,
    )
    .expect("prepare source text for the new object plan");
    let mut plan = plans(&document, &pages);
    plan[0].text_edits = vec![legacy];
    plan[0].text_edits_before_objects = Some(1);
    let object = plan[0]
        .content_objects
        .as_mut()
        .expect("complete page plan")
        .iter_mut()
        .find(|object| object.id == first_id)
        .expect("same ID in the new plan");
    object.text = "Final author text".into();
    let edited = page_tree::write_pdf(Some(SOURCE), &plan, MEMORY, MEMORY)
        .expect("raw prefix and one authored edit");
    let reopened = page_tree::load_pdf(&edited, MEMORY).expect("reopen written PDF");
    let reopened_pages = page_tree::source_pages(
        &reopened,
        page_tree::page_root(&reopened).expect("page tree"),
    )
    .expect("reopened page order");
    let (objects, _) =
        content_objects::read_editable_content_objects(&reopened, &reopened_pages, MEMORY)
            .expect("author and untouched source objects");
    assert_eq!(
        objects
            .iter()
            .filter(|entry| entry.source_index == 0
                && entry.object.id == first_id
                && entry.object.text == "Final author text")
            .count(),
        1
    );
    assert!(
        objects
            .iter()
            .all(|entry| entry.object.text != "Native Tj page 1"
                && entry.object.text != "Prior raw page 1"),
        "neither prior text is redrawn beside the authored replacement"
    );
    assert!(
        objects
            .iter()
            .any(|entry| entry.source_index == 1 && entry.object.text == "Native Tj page 2"),
        "unrelated source pages remain unchanged"
    );
}

#[test]
fn unmanaged_raw_replacements_keep_the_same_scope_when_a_managed_source_is_still_painted() {
    let (document, pages) = fixture();
    let first = targets(&document, pages[0])
        .into_iter()
        .find(|target| target.object.text == "Native Tj page 1")
        .expect("one managed object")
        .object;
    let request: text_edit::PageTextEditRequest = serde_json::from_value(serde_json::json!({
        "sourceIndex":0, "sourceContentObjectIds":[first.id],
        "edits":[{"query":"Native", "replacement":"Updated", "matchCase":true, "wholeWord":false, "unmanagedSourceOnly":true}],
        "objects":[{"id":"record", "text":first.text}],
    })).expect("whole-page replacement with managed and unmanaged sources");
    let result = serde_json::to_value(
        text_edit::validate_text_edits(Some(SOURCE), &[request], MEMORY)
            .expect("validate the two disjoint replacement domains"),
    )
    .expect("replacement DTO");
    assert_eq!(
        result[0]["count"], 1,
        "only the unmodeled TJ contributes a raw edit"
    );
    assert_eq!(
        result[0]["objects"][0]["count"], 1,
        "the same query edits the managed object once"
    );

    let mut plan = plans(&document, &pages);
    let mut raw = text_edit::PdfTextEdit::new("Native".into(), "Updated".into(), true, false);
    raw.expected_count = Some(1);
    raw.unmanaged_source_only = true;
    plan[0].text_edits = vec![raw];
    plan[0].source_content_object_ids = Some(vec![first.id.clone()]);
    plan[0].content_objects = Some(vec![first]);
    let result = page_tree::write_pdf(Some(SOURCE), &plan, MEMORY, MEMORY)
        .expect("a present managed source does not change the raw edit count");
    let reopened = page_tree::load_pdf(&result, MEMORY).expect("reopen the written PDF");
    let page = page_tree::source_pages(
        &reopened,
        page_tree::page_root(&reopened).expect("page root"),
    )
    .expect("page order")[0];
    let texts: Vec<_> = targets(&reopened, page)
        .into_iter()
        .map(|target| target.object.text)
        .collect();
    assert!(
        texts.iter().any(|text| text == "Native Tj page 1"),
        "the managed source remains original"
    );
    assert!(
        texts.iter().any(|text| text == "Updated TJ page 1"),
        "the raw edit replays against its intended source"
    );
}

#[test]
fn browser_numeric_normalization_does_not_promote_untouched_geometry() {
    let (document, pages) = fixture();
    let source = targets(&document, pages[0]);
    let original = &source[0].object;
    let mut roundtrip = original.clone();
    roundtrip.bounds[0] += 1e-15;
    roundtrip.angle += 1e-14;
    assert!(
        super::same_object(original, &roundtrip),
        "JSON and browser angle normalization noise cannot repaint the source"
    );
    roundtrip.font_size += 1.0;
    assert!(
        !super::same_object(original, &roundtrip),
        "an actual typography edit still promotes the object"
    );
}

#[test]
fn user_unit_and_nonuniform_page_transform_keep_physical_font_size() {
    let (mut document, pages) = fixture();
    document
        .get_dictionary_mut(pages[0])
        .expect("page")
        .set("UserUnit", 2);
    let content = Stream::new(
        Dictionary::new(),
        b"q 2 0 0 3 0 0 cm BT /F1 12 Tf 1 0 0 1 20 60 Tm (Scaled) Tj ET Q".to_vec(),
    );
    let stream = document.add_object(content);
    document
        .get_dictionary_mut(pages[0])
        .expect("page")
        .set("Contents", stream);
    let source = targets(&document, pages[0]);
    let object = &source[0].object;
    assert!(
        (object.font_size - 72.0).abs() < 1e-9,
        "font size includes the physical Y transform and page UserUnit exactly once"
    );
    assert!(
        (object.horizontal_scale.expect("effective scale") - 200.0 / 3.0).abs() < 1e-9,
        "nonuniform X/Y transform belongs to horizontal scale"
    );
}

#[test]
fn identical_font_aliases_in_different_resource_scopes_do_not_share_metrics() {
    let (mut document, pages) = fixture();
    let courier = document.add_object(dictionary! {
        "Type" => "Font", "Subtype" => "Type1", "BaseFont" => "Courier", "Encoding" => "WinAnsiEncoding"
    });
    let resources = document
        .get_dictionary_mut(pages[0])
        .expect("page")
        .get_mut(b"Resources")
        .expect("page resources")
        .as_dict_mut()
        .expect("resource dictionary");
    resources.set("Font", dictionary! { "F1" => courier });
    let source = targets(&document, pages[0]);
    assert_eq!(
        source
            .iter()
            .find(|target| target.object.text == "Native Tj page 1")
            .expect("page font")
            .object
            .font_name,
        "Courier",
        "page F1 uses the page font object"
    );
    assert!(
        source
            .iter()
            .filter(|target| target.object.text == "Shared form text")
            .all(|target| target.object.font_name == "Helvetica"),
        "Form F1 remains its own resource dictionary"
    );
}

#[test]
fn direct_graphics_state_font_survives_reopen_and_restores_the_page_font() {
    let (mut document, pages) = fixture();
    let courier = document.add_object(dictionary! {
        "Type" => "Font", "Subtype" => "Type1", "BaseFont" => "Courier", "Encoding" => "WinAnsiEncoding"
    });
    let pair = document.add_object(lopdf::Object::Array(vec![lopdf::Object::Reference(courier), 18.into()]));
    let setting = document.add_object(dictionary! { "Type" => "ExtGState", "Font" => pair });
    let stream = document.add_object(Stream::new(Dictionary::new(),
        b"BT /F1 12 Tf 40 400 Td (Before) Tj ET q /Special gs BT 40 360 Td (Direct) Tj ET Q BT 40 320 Td (After) Tj ET".to_vec()));
    let page = document.get_dictionary_mut(pages[0]).unwrap();
    page.set("Contents", stream);
    page.get_mut(b"Resources").unwrap().as_dict_mut().unwrap().set("ExtGState", dictionary! { "Special" => setting });
    let mut plan = plans(&document, &pages);
    let items = plan[0].content_objects.as_mut().unwrap();
    for text in ["Before", "After"] {
        let item = items.iter().find(|object| object.text == text).unwrap();
        assert_eq!(item.font_name, "Helvetica");
        assert_eq!(item.font_size, 12.0);
    }
    let selected = items.iter_mut().find(|object| object.text == "Direct").unwrap();
    assert_eq!(selected.font_name, "Courier");
    assert_eq!(selected.font_size, 18.0);
    let id = selected.id.clone();
    selected.text = "Edited".into();
    write_objects(&mut document, &pages, &plan);
    assert!(!targets(&document, pages[0]).iter().any(|target| target.object.id == id));
    let bytes = page_tree::serialize(&mut document, MEMORY).unwrap();
    let opened = document_info::inspect_pdf_document(&bytes, MEMORY).unwrap();
    assert!(opened.content_objects.iter().any(|entry| entry.object.id == id && entry.object.text == "Edited"));
}

#[test]
fn identity_h_uses_the_file_character_collection_and_keeps_exact_cid_advances() {
    let (mut document, pages) = fixture();
    let descriptor = document.add_object(dictionary! {
        "Type" => "FontDescriptor", "FontName" => "STSong-Light", "Ascent" => 880,
        "Descent" => -120, "Flags" => 4, "FontBBox" => vec![0.into(), (-120).into(), 1000.into(), 880.into()],
    });
    let descendant = document.add_object(dictionary! {
        "Type" => "Font", "Subtype" => "CIDFontType0", "BaseFont" => "STSong-Light",
        "CIDSystemInfo" => dictionary! { "Registry" => lopdf::Object::string_literal("Adobe"),
            "Ordering" => lopdf::Object::string_literal("GB1"), "Supplement" => 5 },
        "DW" => 900, "W" => vec![4559.into(), lopdf::Object::Array(vec![600.into()])],
        "FontDescriptor" => descriptor,
    });
    let font = document.add_object(dictionary! {
        "Type" => "Font", "Subtype" => "Type0", "BaseFont" => "STSong-Light", "Encoding" => "Identity-H",
        "DescendantFonts" => vec![lopdf::Object::Reference(descendant)],
    });
    let stream = document.add_object(Stream::new(
        Dictionary::new(),
        b"BT /Cjk 18 Tf 1 0 0 1 42 458 Tm <11CF0753> Tj ET\n".to_vec(),
    ));
    let page = document.get_dictionary_mut(pages[0]).expect("fixture page");
    page.set("Contents", stream);
    page.set(
        "Resources",
        dictionary! {"Font" => dictionary! {"Cjk" => font}},
    );
    let first = targets(&document, pages[0]);
    assert_eq!(
        first.len(),
        1,
        "a standard Adobe character collection gives source text"
    );
    let target = &first[0].object;
    assert_eq!(target.text, "中国");
    assert!(
        ((target.bounds[2] - target.bounds[0]) * 360.0 - 27.0).abs() < 1e-3,
        "600 + 900 CID widths at 18 pt determine the exact source advance"
    );

    document
        .get_dictionary_mut(descendant)
        .expect("CID font")
        .set(
            "CIDSystemInfo",
            dictionary! {
                "Registry" => lopdf::Object::string_literal("Custom"),
                "Ordering" => lopdf::Object::string_literal("GB1"), "Supplement" => 5,
            },
        );
    assert!(
        targets(&document, pages[0]).is_empty(),
        "a different registry cannot borrow Adobe's CIDs"
    );
    let unicode = document.add_object(Stream::new(Dictionary::new(),
        b"1 begincodespacerange <0000> <FFFF> endcodespacerange\n2 beginbfchar <11CF> <6587> <0753> <6863> endbfchar\n".to_vec()));
    document
        .get_dictionary_mut(font)
        .expect("Type 0 font")
        .set("ToUnicode", unicode);
    assert_eq!(
        targets(&document, pages[0])[0].object.text,
        "文档",
        "explicit mappings remain authoritative"
    );
    // The first TJ includes an unmapped CID and a known CID. The entire show
    // stays native. The next show starts after both widths and the TJ offset.
    let mixed = document.add_object(Stream::new(Dictionary::new(),
        b"BT /Cjk 18 Tf 1 0 0 1 42 458 Tm [<0002> -100 <11CF>] TJ <0753> Tj ET".to_vec()));
    document.get_dictionary_mut(pages[0]).unwrap().set("Contents", mixed);
    let (known, partial) = super::read_page_inventory(&document, pages[0], None, MEMORY, &mut NativeFonts::new(MEMORY)).unwrap();
    assert!(partial);
    assert_eq!(known.len(), 1);
    assert_eq!(known[0].object.text, "档");
    let offset = (known[0].object.bounds[0] - target.bounds[0]) * 360.0;
    assert!((offset - 28.8).abs() < 1e-3);
    content_objects::exclude_native_text_sources(&mut document, pages[0], &[known[0].object.id.clone()], MEMORY).unwrap();
    let retained = document.get_page_content_with_limit(pages[0], 16 * 1024 * 1024).unwrap();
    let decoded = lopdf::content::Content::decode_strict(&retained).unwrap();
    assert!(decoded.operations.iter().any(|op| op.operator == "TJ"
        && op.operands[0].as_array().is_ok_and(|parts| parts.len() == 3
            && parts[0].as_str().ok() == Some(&[0, 2][..]) && parts[2].as_str().ok() == Some(&[17, 207][..]))));
}

#[test]
fn double_quote_suppression_preserves_spacing_line_move_and_next_text_bounds() {
    let (mut document, pages) = fixture();
    let content = Stream::new(Dictionary::new(),
        b"BT /F1 12 Tf 14 TL 1 0 0 1 40 400 Tm (First) Tj (Quoted) ' 4 2 (Double) \" [-1000] TJ (Following) Tj ET".to_vec());
    let stream = document.add_object(content);
    document
        .get_dictionary_mut(pages[0])
        .expect("page")
        .set("Contents", stream);
    let before = targets(&document, pages[0]);
    let selected = before
        .iter()
        .find(|target| target.object.text == "Double")
        .expect("double-quote source")
        .object
        .id
        .clone();
    let next = before
        .iter()
        .find(|target| target.object.text == "Following")
        .expect("following text")
        .object
        .clone();
    content_objects::exclude_native_text_sources(&mut document, pages[0], &[selected], MEMORY)
        .expect("quoted source suppression");
    let after = targets(&document, pages[0]);
    let following = after
        .iter()
        .find(|target| target.object.id == next.id)
        .expect("same following path");
    assert!(
        super::same_object(&next, &following.object),
        "Tw, Tc, T* and the exact old text advance survive suppression"
    );
    assert!(
        after.iter().any(|target| target.object.text == "Quoted"),
        "the preceding quoted text remains native"
    );
}

#[test]
fn native_inventory_budget_preserves_large_readable_source_and_unmanaged_text() {
    use std::fmt::Write;
    let (mut document, pages) = fixture();
    let mut content = String::new();
    for index in 0..530 {
        writeln!(
            content,
            "BT /F1 12 Tf 1 0 0 1 {} {} Tm (Source {index}) Tj ET",
            20 + index / 50 * 25,
            500 - index % 50 * 9
        )
        .expect("fixture String write");
    }
    let stream = document.add_object(Stream::new(Dictionary::new(), content.into_bytes()));
    document
        .get_dictionary_mut(pages[0])
        .expect("page")
        .set("Contents", stream);
    let bytes = page_tree::serialize(&mut document, MEMORY).expect("large readable source");
    let imported = document_info::inspect_pdf_document(&bytes, MEMORY)
        .expect("budgeted native inventory still opens");
    assert!(
        imported.information.native_content_import_incomplete,
        "partial editable inventory is exposed explicitly"
    );
    let objects = imported
        .content_objects
        .into_iter()
        .filter(|entry| entry.source_index == 0)
        .map(|entry| entry.object)
        .collect::<Vec<_>>();
    assert_eq!(
        objects.len(),
        512,
        "the existing editable-page budget remains bounded"
    );
    let mut plan = PdfPageSpec::new(Some(0), 360.0, 540.0, 0);
    plan.source_content_object_ids = Some(objects.iter().map(|object| object.id.clone()).collect());
    plan.content_objects = Some(objects);
    plan.content_objects.as_mut().expect("managed targets")[0].text =
        "Edited budgeted source".into();
    write_objects(&mut document, &pages[..1], &[plan]);
    assert_eq!(
        targets(&document, pages[0]).len(),
        529,
        "editing one inventoried object preserves all 18 unmanaged source records"
    );
    assert!(
        targets(&document, pages[0])
            .iter()
            .any(|target| target.object.text == "Source 529"),
        "the omitted tail remains in native content"
    );
}

#[test]
fn protected_native_ordinals_count_without_changing_the_selected_or_next_operand() {
    let (document, pages) = fixture();
    let first = targets(&document, pages[0]).into_iter()
        .find(|target| target.object.text == "Native Tj page 1").unwrap();
    for (occurrence, expected) in [(0, 0), (1, 1)] {
        let request: text_edit::PageTextEditRequest = serde_json::from_value(serde_json::json!({
            "sourceIndex":0, "protectedSourceIds":[first.object.id],
            "edits":[{"query":"Native", "replacement":"Edited", "matchCase":true,
                "wholeWord":false, "occurrence":occurrence}],
        })).unwrap();
        let result = serde_json::to_value(
            text_edit::validate_text_edits(Some(SOURCE), &[request], MEMORY).unwrap(),
        ).unwrap();
        assert_eq!(result[0]["count"], expected);
        assert_eq!(result[0]["objects"], serde_json::json!([]));
    }
}

#[test]
fn mixed_native_paint_preserves_fractional_crop_edges_before_page_rotation() {
    let (mut document, pages) = fixture();
    let stream = document.add_object(Stream::new(Dictionary::new(),
        b"q 20.25 35.5 100 80 re f Q BT /F1 12 Tf 30 70 Td (Inside) Tj ET".to_vec()));
    let page = document.get_dictionary_mut(pages[0]).unwrap();
    page.set("Contents", stream);
    page.set("MediaBox", vec![0.into(), 0.into(), 300.into(), 300.into()]);
    page.set("CropBox", vec![10.into(), 20.into(), 210.into(), 220.into()]);
    page.set("Rotate", 90);
    let bytes = page_tree::serialize(&mut document, MEMORY).unwrap();
    let opened = document_info::inspect_pdf_document(&bytes, MEMORY).unwrap();
    assert_eq!(opened.pages[0].rotation, 90);
    assert!(opened.content_objects.iter().any(|entry| entry.object.text == "Inside"));
    let edges = opened.information.native_paint_edges[0].unwrap();
    for (measured, expected) in edges.into_iter().zip([0.05125, 0.5225, 0.55125, 0.9225]) {
        assert!((measured - expected).abs() < 1e-10);
    }
}

#[test]
fn each_nested_form_uses_its_own_matrix_bbox_and_caller_clip_for_destinations() {
    let (mut document, pages) = fixture();
    let leaf = document.add_object(Stream::new(dictionary! {
        "Type" => "XObject", "Subtype" => "Form",
        "BBox" => vec![0.into(), 0.into(), 4.into(), 6.into()],
        "Matrix" => vec![1.into(), 0.into(), 0.into(), 1.into(), 1.into(), 2.into()],
    }, b"-5 -5 20 20 re f 0 0 1 1 re W n".to_vec()));
    let parent = document.add_object(Stream::new(dictionary! {
        "Type" => "XObject", "Subtype" => "Form",
        "BBox" => vec![0.into(), 0.into(), 8.into(), 7.into()],
        "Resources" => dictionary! { "XObject" => dictionary! { "Leaf" => leaf } },
    }, b"/Leaf Do".to_vec()));
    let stream = document.add_object(Stream::new(Dictionary::new(),
        b"q 2 0 10 16 re W n /Parent Do Q q 1 0 0 1 8.25 5 cm /Parent Do Q".to_vec()));
    let page = document.get_dictionary_mut(pages[0]).unwrap();
    page.set("Contents", stream);
    page.set("Resources", dictionary! { "XObject" => dictionary! { "Parent" => parent } });
    page.set("MediaBox", vec![0.into(), 0.into(), 16.into(), 16.into()]);
    page.set("CropBox", vec![0.into(), 0.into(), 16.into(), 16.into()]);
    let bytes = page_tree::serialize(&mut document, MEMORY).unwrap();
    let opened = document_info::inspect_pdf_document(&bytes, MEMORY).unwrap();
    assert_eq!(opened.information.native_paint_edges[0], Some([0.125, 0.25, 13.25 / 16., 0.875]));
}
