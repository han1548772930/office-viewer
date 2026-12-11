use std::collections::BTreeSet;

use lopdf::{Dictionary, Document, ObjectId, Stream, dictionary};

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
fn unchanged_full_object_plan_keeps_source_streams_and_has_no_author_layer() {
    let (mut document, pages) = fixture();
    let before = pages
        .iter()
        .map(|&page| document.get_page_content(page).expect("source content"))
        .collect::<Vec<_>>();
    let plans = plans(&document, &pages);
    write_objects(&mut document, &pages, &plans);
    for (&page, before) in pages.iter().zip(before) {
        assert_eq!(
            document.get_page_content(page).expect("retained content"),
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
        .get_page_content(pages[1])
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
            .get_page_content(pages[1])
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
    write_objects(&mut document, &pages, &plans);
    assert!(
        !targets(&document, pages[0])
            .iter()
            .any(|target| target.object.id == id),
        "old source string is suppressed rather than covered"
    );
    let bytes = page_tree::serialize(&mut document, MEMORY).expect("native PDF serialization");
    let reopened = document_info::inspect_pdf_document(&bytes, MEMORY).expect("native reopen");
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
