use std::collections::BTreeSet;

use lopdf::{Dictionary, Document, Object, ObjectId, Stream, dictionary};
use office_pdf::{
    PdfContentObjectSpec, PdfError, PdfLinkTarget, PdfPageSpec, PdfStructuredContent,
    copy_pdf_page, inspect_pdf_document, write_pdf,
};
use serde_json::json;

const WORKING: usize = 32 * 1024 * 1024;
const OUTPUT: usize = 4 * 1024 * 1024;

fn save(document: &mut Document) -> Vec<u8> {
    let mut bytes = Vec::new();
    document.save_to(&mut bytes).expect("save native fixture");
    bytes
}

fn source() -> Vec<u8> {
    let mut document = Document::with_version("1.7");
    let tree = document.add_object(dictionary! {
        "Type" => "Pages", "MediaBox" => vec![0.into(), 0.into(), 200.into(), 300.into()],
        "Rotate" => 90, "Resources" => Dictionary::new(),
    });
    let content = document.add_object(Stream::new(
        Dictionary::new(),
        b"q 0 0 m 1 1 l S Q\n".to_vec(),
    ));
    let first = document
        .add_object(dictionary! { "Type" => "Page", "Parent" => tree, "Contents" => content });
    let last = document.add_object(dictionary! { "Type" => "Page", "Parent" => tree });
    let self_link = document.add_object(dictionary! {
        "Type" => "Annot", "Subtype" => "Link", "NM" => Object::string_literal("office-link-100"), "P" => first,
        "Rect" => vec![20.into(), 40.into(), 60.into(), 80.into()],
        "QuadPoints" => vec![20.into(), 80.into(), 60.into(), 80.into(), 20.into(), 40.into(), 60.into(), 40.into()],
        "Dest" => vec![Object::Reference(first), "Fit".into()],
    });
    let other_link = document.add_object(dictionary! {
        "Type" => "Annot", "Subtype" => "Link", "NM" => Object::string_literal("office-link-101"), "P" => first,
        "Rect" => vec![90.into(), 40.into(), 130.into(), 80.into()], "Dest" => Object::string_literal("other"),
    });
    let note = document.add_object(dictionary! {
        "Type" => "Annot", "Subtype" => "Text", "NM" => Object::string_literal("note-original"), "P" => first,
        "Rect" => vec![140.into(), 40.into(), 160.into(), 60.into()], "Contents" => Object::string_literal("review"),
    });
    let reply = document.add_object(dictionary! {
        "Type" => "Annot", "Subtype" => "Text", "NM" => Object::string_literal("reply-original"), "P" => first,
        "Rect" => vec![140.into(), 40.into(), 160.into(), 60.into()], "IRT" => note, "Contents" => Object::string_literal("reply"),
    });
    let field = document.add_object(dictionary! { "FT" => "Tx", "T" => Object::string_literal("customer"), "V" => Object::string_literal("original") });
    let widget = |document: &mut Document, page| {
        document.add_object(dictionary! {
            "Type" => "Annot", "Subtype" => "Widget", "Parent" => field, "P" => page,
            "Rect" => vec![10.into(), 100.into(), 100.into(), 120.into()],
        })
    };
    let first_widget = widget(&mut document, first);
    let last_widget = widget(&mut document, last);
    document
        .get_dictionary_mut(field)
        .expect("shared field")
        .set(
            "Kids",
            vec![
                Object::Reference(first_widget),
                Object::Reference(last_widget),
            ],
        );
    document.get_dictionary_mut(first).expect("first leaf").set(
        "Annots",
        vec![
            self_link.into(),
            other_link.into(),
            note.into(),
            reply.into(),
            first_widget.into(),
        ],
    );
    document
        .get_dictionary_mut(last)
        .expect("last leaf")
        .set("Annots", vec![Object::Reference(last_widget)]);
    let pages = document.get_dictionary_mut(tree).expect("source tree");
    pages.set(
        "Kids",
        vec![Object::Reference(first), Object::Reference(last)],
    );
    pages.set("Count", 2);
    let form = document.add_object(dictionary! { "Fields" => vec![Object::Reference(field)], "CO" => vec![Object::Reference(field)] });
    let catalog = document.add_object(dictionary! {
        "Type" => "Catalog", "Pages" => tree, "AcroForm" => form,
        "Names" => dictionary! { "Dests" => dictionary! { "Names" => vec![Object::string_literal("other"), Object::Array(vec![last.into(), "Fit".into()])] } },
        "PageLabels" => dictionary! { "Nums" => vec![Object::Integer(0), Object::Dictionary(dictionary! { "S" => "D", "P" => Object::string_literal("p-"), "St" => 3 })] },
    });
    document.trailer.set("Root", catalog);
    save(&mut document)
}

fn page_ids(document: &Document) -> Vec<ObjectId> {
    document.get_pages().into_values().collect()
}

#[test]
fn copied_streams_and_widget_field_branches_are_independent_after_native_reopening() {
    let copied = copy_pdf_page(&source(), 0, WORKING, OUTPUT).expect("copy the selected page");
    assert!(
        copied.warnings.is_empty(),
        "ordinary native pages need no review diagnostic"
    );
    let mut document = Document::load_mem(&copied.bytes).expect("reopen copied native bytes");
    let pages = page_ids(&document);
    assert_eq!(
        pages.len(),
        3,
        "one page is inserted after the selected leaf"
    );
    let stream = |page| {
        document
            .get_dictionary(page)
            .expect("page")
            .get(b"Contents")
            .and_then(Object::as_reference)
            .expect("indirect content")
    };
    let original = stream(pages[0]);
    let duplicate = stream(pages[1]);
    assert_ne!(
        original, duplicate,
        "editing the duplicate must not mutate the source stream"
    );
    if let Object::Stream(stream) = document.objects.get_mut(&duplicate).expect("copied stream") {
        stream.content.extend_from_slice(b"% independent\n");
    }
    assert_eq!(
        document
            .get_object(original)
            .and_then(Object::as_stream)
            .expect("original stream")
            .content,
        b"q 0 0 m 1 1 l S Q\n"
    );
    let form = document
        .catalog()
        .expect("catalog")
        .get_deref(b"AcroForm", &document)
        .and_then(Object::as_dict)
        .expect("AcroForm");
    let fields = form
        .get_deref(b"Fields", &document)
        .and_then(Object::as_array)
        .expect("root fields");
    assert_eq!(
        fields.len(),
        2,
        "the original and copied field namespace are both retained"
    );
    let original_field = document
        .dereference(&fields[0])
        .expect("original field")
        .1
        .as_dict()
        .expect("field dictionary");
    assert_eq!(
        original_field
            .get_deref(b"Kids", &document)
            .and_then(Object::as_array)
            .expect("original widgets")
            .len(),
        2
    );
    let namespace = document
        .dereference(&fields[1])
        .expect("copy namespace")
        .1
        .as_dict()
        .expect("namespace");
    let copied_root = &namespace
        .get_deref(b"Kids", &document)
        .and_then(Object::as_array)
        .expect("copied roots")[0];
    let copied_field = document
        .dereference(copied_root)
        .expect("copied field")
        .1
        .as_dict()
        .expect("copied field dictionary");
    let widgets = copied_field
        .get_deref(b"Kids", &document)
        .and_then(Object::as_array)
        .expect("copied widgets");
    assert_eq!(
        widgets.len(),
        1,
        "the other physical page's widget stays in the original field"
    );
    let widget = document
        .dereference(&widgets[0])
        .expect("copied widget")
        .1
        .as_dict()
        .expect("widget dictionary");
    assert_eq!(
        widget
            .get(b"P")
            .and_then(Object::as_reference)
            .expect("widget page"),
        pages[1]
    );
    assert_eq!(
        form.get_deref(b"CO", &document)
            .and_then(Object::as_array)
            .expect("calculation order")
            .len(),
        2
    );
}

#[test]
fn self_links_other_page_targets_reply_threads_quads_and_page_labels_keep_their_semantics() {
    let copied = copy_pdf_page(&source(), 0, WORKING, OUTPUT).expect("copy with navigation");
    let inspection =
        inspect_pdf_document(&copied.bytes, WORKING).expect("inspect complete copied file");
    assert_eq!(
        inspection.information.page_labels.expect("native labels"),
        ["p-3", "p-3", "p-4"]
    );
    let targets: Vec<_> = inspection
        .links
        .iter()
        .map(|link| {
            let target = match link.target {
                PdfLinkTarget::Page { source_index, .. } => source_index,
                _ => usize::MAX,
            };
            (link.source_index, target)
        })
        .collect();
    assert_eq!(
        targets,
        [(0, 0), (0, 2), (1, 1), (1, 2)],
        "self targets follow the duplicate; other pages remain original"
    );
    assert_eq!(
        inspection.links[0].quads, inspection.links[2].quads,
        "native quad geometry is unchanged"
    );
    let link_ids: BTreeSet<_> = inspection
        .links
        .iter()
        .map(|link| link.id.as_str())
        .collect();
    assert_eq!(
        link_ids.len(),
        4,
        "both original and copied links have stable independent IDs"
    );
    for link in inspection
        .links
        .iter()
        .filter(|link| link.source_index == 1)
    {
        let suffix = link
            .id
            .strip_prefix("office-link-")
            .expect("authored copy link ID");
        assert!(
            !suffix.is_empty() && suffix.bytes().all(|byte| byte.is_ascii_digit()),
            "copied links retain the public authored ID grammar"
        );
    }
    let copied_notes: Vec<_> = inspection
        .annotations
        .iter()
        .filter(|note| note.source_index == 1)
        .collect();
    assert_eq!(
        copied_notes.len(),
        2,
        "both review annotations are retained"
    );
    let parent = copied_notes
        .iter()
        .find(|note| note.content == "review")
        .expect("copied parent");
    let reply = copied_notes
        .iter()
        .find(|note| note.content == "reply")
        .expect("copied reply");
    assert_eq!(
        reply.parent_id.as_deref(),
        Some(parent.id.as_str()),
        "the copied reply belongs to the copied parent"
    );
    assert_ne!(
        parent.id, "note-original",
        "the original review thread remains independent"
    );
}

fn authored_spec(id: &str, kind: &str, body: serde_json::Value) -> PdfContentObjectSpec {
    serde_json::from_value(json!({
        "id": id, "kind": kind, "bounds": [0.1,0.1,0.9,0.9], "angle": 0, "fill": null, "stroke": null,
        "lineWidth": 1, "text": "", "fontName": "Helvetica", "fontSize": 12, "bold": false, "italic": false,
        "textColor": [0,0,0], "alignment": "left", "wrap": true, "direction": "ltr", "basisRotation": 90, "body": body,
    })).expect("valid native authoring specification")
}

#[test]
fn repeated_copies_remap_all_story_ids_but_preserve_authored_table_theme_and_merges() {
    let blocks: Vec<_> = (0..80)
        .map(|index| json!({"id":format!("block-{index}"),"text":"copy"}))
        .collect();
    let paragraph = authored_spec(
        "paragraph",
        "paragraph",
        json!({"kind":"paragraph","blocks":blocks}),
    );
    let table = authored_spec(
        "table",
        "table",
        json!({"kind":"table","rowCount":1,"columnCount":2,
        "rowSizes":[40],"columnSizes":[60,60],"cells":[{"id":"left","text":"merged"},{"id":"right","text":"covered"}],
        "merges":[{"top":0,"left":0,"bottom":0,"right":1}],"theme":{"styleId":"medium","options":{"bandRow":true,"firstRow":false}}}),
    );
    let mut plan = [
        PdfPageSpec::new(Some(0), 200.0, 300.0, 90),
        PdfPageSpec::new(Some(1), 200.0, 300.0, 90),
    ];
    plan[0].content_objects = Some(vec![paragraph, table]);
    let authored = write_pdf(Some(&source()), &plan, WORKING, OUTPUT)
        .expect("write real authored native layers");
    let once = copy_pdf_page(&authored, 0, WORKING, OUTPUT).expect("first copy");
    let twice = copy_pdf_page(&once.bytes, 0, WORKING, OUTPUT).expect("second copy");
    let inspection = inspect_pdf_document(&twice.bytes, WORKING).expect("reopen repeated copies");
    let object_ids: BTreeSet<_> = inspection
        .content_objects
        .iter()
        .map(|object| object.object.id.as_str())
        .collect();
    assert_eq!(
        object_ids.len(),
        6,
        "all authored objects remain independently addressable"
    );
    let mut records = BTreeSet::new();
    let mut theme_values = Vec::new();
    for object in &inspection.content_objects {
        match object.object.body.as_ref().expect("copied story") {
            PdfStructuredContent::Paragraph { blocks } => {
                for block in blocks {
                    assert!(
                        records.insert(block.id.as_str()),
                        "a copied paragraph record must have a unique identity"
                    );
                }
            }
            PdfStructuredContent::Table {
                cells,
                theme,
                merges,
                ..
            } => {
                for cell in cells {
                    assert!(
                        records.insert(cell.id.as_str()),
                        "a copied table cell must have a unique identity"
                    );
                }
                theme_values.push((
                    serde_json::to_value(theme).expect("theme"),
                    serde_json::to_value(merges).expect("merges"),
                ));
            }
            _ => panic!("fixture contains only paragraph and table stories"),
        }
    }
    assert_eq!(
        records.len(),
        246,
        "all source and duplicate text records are retained"
    );
    assert_eq!(theme_values.len(), 3);
    assert!(
        theme_values.windows(2).all(|pair| pair[0] == pair[1]),
        "style identities, explicit false switches and merges are preserved"
    );
}

#[test]
fn invalid_targets_signatures_and_budget_failures_return_no_partial_file() {
    let bytes = source();
    assert!(
        matches!(
            copy_pdf_page(&bytes, 2, WORKING, OUTPUT),
            Err(PdfError::Invalid(_))
        ),
        "the page index must refer to an existing leaf"
    );
    assert!(
        matches!(copy_pdf_page(&bytes, 0, WORKING, 1), Err(PdfError::Limit)),
        "output is bounded before publication"
    );
    assert!(
        matches!(copy_pdf_page(&bytes, 0, 1, OUTPUT), Err(PdfError::Limit)),
        "input parsing is bounded"
    );
    let mut signed = Document::load_mem(&bytes).expect("native source");
    let signature = signed.add_object(dictionary! { "Type" => "Sig", "ByteRange" => vec![0.into(), 1.into(), 2.into(), 3.into()] });
    signed
        .catalog_mut()
        .expect("catalog")
        .set("Perms", dictionary! { "DocMDP" => signature });
    assert!(
        matches!(
            copy_pdf_page(&save(&mut signed), 0, WORKING, OUTPUT),
            Err(PdfError::Signed)
        ),
        "page cloning cannot silently invalidate an existing signature"
    );
}
