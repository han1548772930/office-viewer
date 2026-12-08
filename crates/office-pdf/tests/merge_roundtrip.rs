use lopdf::{Document, Object, dictionary};
use office_pdf::{PdfLinkTarget, inspect_pdf_document, merge_pdf};

const WORKING: usize = 32 * 1024 * 1024;
const OUTPUT: usize = 4 * 1024 * 1024;

fn source(title: &str, width: i64) -> Vec<u8> {
    let mut document = Document::with_version("1.7");
    let tree = document.add_object(dictionary! {
        "Type" => "Pages", "MediaBox" => vec![0.into(), 0.into(), width.into(), 300.into()],
        "Rotate" => 90,
    });
    let first = document.add_object(dictionary! { "Type" => "Page", "Parent" => tree });
    let last = document.add_object(dictionary! { "Type" => "Page", "Parent" => tree });
    let and_next = document.add_object(dictionary! {
        "Subtype" => "Link", "Rect" => vec![20.into(), 40.into(), 55.into(), 90.into()],
        "Dest" => Object::string_literal("same"),
    });
    document
        .get_dictionary_mut(first)
        .expect("source page")
        .set("Annots", vec![and_next.into()]);
    let pages = document.get_dictionary_mut(tree).expect("source pages");
    pages.set(
        "Kids",
        vec![Object::Reference(first), Object::Reference(last)],
    );
    pages.set("Count", 2);
    let outlines = document.add_object(dictionary! { "Type" => "Outlines" });
    let bookmark = document.add_object(dictionary! {
        "Title" => lopdf::text_string(title), "Parent" => outlines,
        "A" => dictionary! { "S" => "GoTo", "D" => Object::string_literal("same") },
    });
    let outline = document
        .get_dictionary_mut(outlines)
        .expect("source outlines");
    outline.set("First", bookmark);
    outline.set("Last", bookmark);
    outline.set("Count", 1);
    let catalog = document.add_object(dictionary! {
        "Type" => "Catalog", "Pages" => tree, "Outlines" => outlines,
        "Names" => dictionary! { "Dests" => dictionary! {
            "Names" => vec![Object::string_literal("same"), Object::Array(vec![last.into(), "Fit".into()])],
        } },
    });
    document.trailer.set("Root", catalog);
    let mut bytes = Vec::new();
    document
        .save_to(&mut bytes)
        .expect("write original native sample");
    bytes
}

#[test]
fn merge_preserves_each_original_destination_when_inserting_between_pages() {
    let base = source("Main", 200);
    let addition = source("Appendix", 400);
    let result =
        merge_pdf(&base, &[&addition], 1, WORKING, OUTPUT).expect("insert two native pages");
    let opened = inspect_pdf_document(&result.bytes, WORKING)
        .expect("independently read written object graph");
    let dimensions: Vec<_> = opened
        .pages
        .iter()
        .map(|page| (page.width as i64, page.rotation))
        .collect();
    assert_eq!(dimensions, [(200, 90), (400, 90), (400, 90), (200, 90)]);
    let bookmarks: Vec<_> = opened
        .outline
        .iter()
        .map(|entry| (entry.title.as_str(), entry.source_index))
        .collect();
    assert_eq!(bookmarks, [("Main", Some(3)), ("Appendix", Some(2))]);
    assert!(
        opened.links.iter().any(|link| link.source_index == 0
            && matches!(link.target, PdfLinkTarget::Page { source_index: 3 })),
        "the first file resolves its own name after mutation"
    );
    assert!(
        opened.links.iter().any(|link| link.source_index == 1
            && matches!(link.target, PdfLinkTarget::Page { source_index: 2 })),
        "the second file resolves its own name"
    );
    assert!(
        result
            .warnings
            .iter()
            .any(|warning| warning == "MERGE_DUPLICATE_NAME_RENAMED"),
        "duplicate names reported at the merge boundary"
    );
}
