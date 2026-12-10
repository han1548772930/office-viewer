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
    let name = document.add_object(Object::string_literal("same"));
    let indirect_name = document.add_object(Object::Reference(name));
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
        "A" => dictionary! { "S" => "GoTo", "D" => indirect_name },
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
            && matches!(
                link.target,
                PdfLinkTarget::Page {
                    source_index: 3,
                    ..
                }
            )),
        "the first file resolves its own name after mutation"
    );
    assert!(
        opened.links.iter().any(|link| link.source_index == 1
            && matches!(
                link.target,
                PdfLinkTarget::Page {
                    source_index: 2,
                    ..
                }
            )),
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

#[test]
fn merge_keeps_label_ranges_from_each_document_at_the_written_positions() {
    let mut base = Document::load_mem(&source("Main", 200)).expect("read main source");
    let with_label = |document: &mut Document, prefix: &str, style: &str, start: i64| {
        let ranges = vec![
            0.into(),
            Object::Dictionary(dictionary! {
                "S" => Object::Name(style.as_bytes().to_vec()), "P" => Object::string_literal(prefix), "St" => start
            }),
        ];
        let labels = document.add_object(dictionary! { "Nums" => ranges });
        document
            .catalog_mut()
            .expect("source catalog")
            .set("PageLabels", labels);
        let mut bytes = Vec::new();
        document
            .save_to(&mut bytes)
            .expect("save the labeled source");
        bytes
    };
    let main = with_label(&mut base, "Ch-", "R", 1);
    let mut addition = Document::load_mem(&source("Appendix", 400)).expect("read labeled addition");
    let addition = with_label(&mut addition, "Ap-", "D", 4);
    let plain = source("Notes", 180);
    let merged = merge_pdf(&main, &[&addition, &plain], 1, WORKING, OUTPUT)
        .expect("merge two files between the base pages");
    let labels = inspect_pdf_document(&merged.bytes, WORKING)
        .expect("inspect merged labels")
        .information
        .page_labels
        .unwrap();
    assert_eq!(labels, ["Ch-I", "Ap-4", "Ap-5", "4", "5", "Ch-II"]);
    let reopened = Document::load_mem(&merged.bytes).expect("open merged native PDF");
    let ranges = reopened
        .catalog()
        .expect("merged catalog")
        .get_deref(b"PageLabels", &reopened)
        .and_then(Object::as_dict)
        .expect("read combined native label tree");
    let actual = ranges
        .get_deref(b"Nums", &reopened)
        .and_then(Object::as_array)
        .expect("read combined label ranges");
    assert_eq!(
        actual,
        &vec![
            0.into(),
            Object::Dictionary(
                dictionary! { "S" => "R", "P" => Object::string_literal("Ch-"), "St" => 1 }
            ),
            1.into(),
            Object::Dictionary(
                dictionary! { "S" => "D", "P" => Object::string_literal("Ap-"), "St" => 4 }
            ),
            3.into(),
            Object::Dictionary(dictionary! { "S" => "D", "St" => 4 }),
            5.into(),
            Object::Dictionary(
                dictionary! { "S" => "R", "P" => Object::string_literal("Ch-"), "St" => 2 }
            ),
        ],
        "base and appendix labels remain stable while unlabeled pages receive physical numbers"
    );
}
