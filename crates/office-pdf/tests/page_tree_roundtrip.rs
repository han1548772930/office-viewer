use lopdf::content::{Content, Operation};
use lopdf::{Dictionary, Document, Object, ObjectId, Stream, dictionary};
use office_pdf::{
    PdfLinkTarget, PdfPageSpec, PdfSearch, PdfSearchPage, inspect_pdf, inspect_pdf_document,
    render_pdf_page, write_pdf,
};

const WORKING_BYTES: usize = 8 * 1024 * 1024;
const OUTPUT_BYTES: usize = 256 * 1024;

fn rectangle(coordinates: [i32; 4]) -> Vec<Object> {
    coordinates.into_iter().map(Object::from).collect()
}

fn text_stream(document: &mut Document, text: &str) -> ObjectId {
    let content = Content {
        operations: vec![
            Operation::new("BT", vec![]),
            Operation::new("Tf", vec!["F1".into(), 12.into()]),
            Operation::new("Td", vec![72.into(), 640.into()]),
            Operation::new("Tj", vec![Object::string_literal(text)]),
            Operation::new("ET", vec![]),
        ],
    };
    let encoded = content
        .encode()
        .expect("encode the fixture's PDF text operators");
    document.add_object(Stream::new(Dictionary::new(), encoded))
}

fn font_resources(document: &mut Document, face: &str) -> ObjectId {
    let font = document.add_object(dictionary! {
        "Type" => "Font",
        "Subtype" => "Type1",
        "BaseFont" => Object::Name(face.as_bytes().to_vec()),
        "Encoding" => "WinAnsiEncoding",
    });
    document.add_object(dictionary! { "Font" => dictionary! { "F1" => font } })
}

fn nested_source_pdf() -> Vec<u8> {
    let mut document = Document::with_version("1.7");
    let root = document.new_object_id();
    let branch = document.new_object_id();
    let inner = document.new_object_id();
    let first = document.new_object_id();
    let root_resources = font_resources(&mut document, "Courier");
    let branch_resources = font_resources(&mut document, "Helvetica");
    let root_crop = document.add_object(rectangle([10, 20, 600, 790]));
    let branch_crop = document.add_object(rectangle([30, 40, 500, 700]));

    let note = document.add_object(dictionary! {
        "Type" => "Annot",
        "Subtype" => "Text",
        "Rect" => rectangle([76, 110, 96, 130]),
        "Contents" => Object::string_literal("Retained native note"),
        "P" => first,
    });
    let first_text = text_stream(&mut document, "Inherited page text");
    document.objects.insert(
        first,
        dictionary! {
            "Type" => "Page",
            "Parent" => branch,
            "Annots" => vec![Object::Reference(note)],
            "Contents" => first_text,
        }
        .into(),
    );
    let middle_text = text_stream(&mut document, "Deleted page text");
    let middle = document.add_object(dictionary! {
        "Type" => "Page",
        "Parent" => inner,
        "Contents" => middle_text,
        "Rotate" => 90,
    });
    let last_text = text_stream(&mut document, "Last page text");
    let last = document.add_object(dictionary! {
        "Type" => "Page",
        "Parent" => root,
        "Contents" => last_text,
    });

    document.objects.insert(
        inner,
        dictionary! {
            "Type" => "Pages",
            "Parent" => branch,
            "Kids" => vec![Object::Reference(middle)],
            "Count" => 1,
            "MediaBox" => rectangle([40, 50, 440, 700]),
        }
        .into(),
    );
    document.objects.insert(
        branch,
        dictionary! {
            "Type" => "Pages",
            "Parent" => root,
            "Kids" => vec![Object::Reference(first), Object::Reference(inner)],
            "Count" => 2,
            "CropBox" => branch_crop,
            "Resources" => branch_resources,
            "Rotate" => -90,
        }
        .into(),
    );
    document.objects.insert(
        root,
        dictionary! {
            "Type" => "Pages",
            "Kids" => vec![Object::Reference(branch), Object::Reference(last)],
            "Count" => 3,
            "MediaBox" => rectangle([0, 0, 610, 810]),
            "CropBox" => root_crop,
            "Resources" => root_resources,
            "Rotate" => 180,
        }
        .into(),
    );
    let catalog = document.add_object(dictionary! { "Type" => "Catalog", "Pages" => root });
    document.trailer.set("Root", catalog);
    let mut bytes = Vec::new();
    document
        .save_to(&mut bytes)
        .expect("serialize the nested PDF fixture");
    bytes
}

fn geometries(bytes: &[u8]) -> Vec<(f64, f64, i32)> {
    inspect_pdf(bytes, WORKING_BYTES)
        .expect("inspect page geometry from native PDF bytes")
        .into_iter()
        .map(|page| (page.width, page.height, page.rotation))
        .collect()
}

fn entry<'document>(
    document: &'document Document,
    dictionary: &'document Dictionary,
    name: &[u8],
) -> &'document Object {
    let object = dictionary
        .get(name)
        .expect("find expected native dictionary entry");
    document
        .dereference(object)
        .expect("resolve native dictionary entry")
        .1
}

fn box_coordinates(document: &Document, page: &Dictionary, name: &[u8]) -> [f64; 4] {
    let coordinates = entry(document, page, name)
        .as_array()
        .expect("read native page box");
    assert_eq!(
        coordinates.len(),
        4,
        "a PDF rectangle stores its four original coordinates"
    );
    std::array::from_fn(|index| {
        coordinates[index]
            .as_float_f64()
            .expect("read a numeric PDF box coordinate")
    })
}

fn text_font<'document>(
    document: &'document Document,
    page: &'document Dictionary,
) -> &'document [u8] {
    let resources = entry(document, page, b"Resources")
        .as_dict()
        .expect("read page resources");
    let fonts = entry(document, resources, b"Font")
        .as_dict()
        .expect("read the resource fonts");
    let font = entry(document, fonts, b"F1")
        .as_dict()
        .expect("resolve the text operator's font");
    entry(document, font, b"BaseFont")
        .as_name()
        .expect("read the native font name")
}

#[test]
fn native_page_edits_preserve_inherited_content_and_annotations_on_reopen() {
    let source = nested_source_pdf();
    assert_eq!(
        geometries(&source),
        vec![(470.0, 660.0, 270), (400.0, 650.0, 90), (590.0, 770.0, 180)],
        "nested input uses nearest inherited crop, media intersection and effective rotation",
    );

    let blank_width = 240.123_456_25;
    let plan = [
        PdfPageSpec::new(Some(2), 590.0, 770.0, 90),
        PdfPageSpec::new(None, blank_width, 320.0, 0),
        PdfPageSpec::new(Some(0), 470.0, 660.0, 270),
    ];
    let output = write_pdf(Some(&source), &plan, WORKING_BYTES, OUTPUT_BYTES)
        .expect("write a native page move, deletion, blank insertion and rotation");
    assert_eq!(
        geometries(&output),
        vec![
            (590.0, 770.0, 90),
            (blank_width, 320.0, 0),
            (470.0, 660.0, 270)
        ],
        "retained pages keep their crop size, while the new page uses its chosen paper size",
    );

    let reopened = Document::load_mem(&output).expect("open edited bytes with the native reader");
    let pages = reopened.get_pages();
    assert_eq!(
        pages.len(),
        3,
        "only the requested three pages remain reachable"
    );
    assert_eq!(
        reopened
            .extract_text(&[1])
            .expect("extract text from the moved page")
            .trim(),
        "Last page text",
    );
    assert_eq!(
        reopened
            .extract_text(&[3])
            .expect("extract text using the nested branch font")
            .trim(),
        "Inherited page text",
    );
    let moved = reopened
        .get_dictionary(pages[&1])
        .expect("read the moved native page");
    let blank = reopened
        .get_dictionary(pages[&2])
        .expect("read the inserted native page");
    let retained = reopened
        .get_dictionary(pages[&3])
        .expect("read the retained native page");
    assert_eq!(text_font(&reopened, moved), b"Courier");
    assert_eq!(text_font(&reopened, retained), b"Helvetica");
    assert_eq!(
        box_coordinates(&reopened, retained, b"MediaBox"),
        [0.0, 0.0, 610.0, 810.0]
    );
    assert_eq!(
        box_coordinates(&reopened, retained, b"CropBox"),
        [30.0, 40.0, 500.0, 700.0]
    );
    assert_eq!(
        box_coordinates(&reopened, blank, b"MediaBox"),
        [0.0, 0.0, blank_width, 320.0]
    );
    assert!(
        reopened.get_page_contents(pages[&2]).is_empty(),
        "the blank page does not acquire the neighboring page's content streams",
    );

    let annotations = entry(&reopened, retained, b"Annots")
        .as_array()
        .expect("read annotations");
    assert_eq!(
        annotations.len(),
        1,
        "the original text note remains reachable from its page"
    );
    let note = reopened
        .dereference(&annotations[0])
        .expect("resolve the text note")
        .1;
    let note = note.as_dict().expect("read the annotation dictionary");
    assert_eq!(
        entry(&reopened, note, b"Subtype")
            .as_name()
            .expect("read note type"),
        b"Text"
    );
    assert_eq!(
        entry(&reopened, note, b"Contents")
            .as_str()
            .expect("read note content"),
        b"Retained native note",
    );
    assert_eq!(
        note.get(b"P")
            .and_then(Object::as_reference)
            .expect("read the note's page reference"),
        pages[&3],
        "the annotation must point to its original page at the new position",
    );
}

#[test]
fn unchanged_native_page_plan_returns_original_pdf_bytes() {
    let source = nested_source_pdf();
    let plan: Vec<_> = geometries(&source)
        .into_iter()
        .enumerate()
        .map(|(index, (width, height, rotation))| {
            PdfPageSpec::new(Some(index), width, height, rotation)
        })
        .collect();
    let output = write_pdf(Some(&source), &plan, WORKING_BYTES, OUTPUT_BYTES)
        .expect("an unchanged native page plan remains writable");
    assert_eq!(
        output, source,
        "no page edit requires no changes to the source byte stream"
    );
}

#[test]
fn native_file_inspection_reads_unicode_properties_and_local_link_geometry() {
    let source = nested_source_pdf();
    let mut document = Document::load_mem(&source).unwrap();
    let pages = document.get_pages();
    let title = "项目目录";
    let properties = document.add_object(dictionary! {
        "Title" => lopdf::text_string(title),
        "Producer" => lopdf::text_string("Native PDF fixture"),
    });
    document.trailer.set("Info", properties);
    document
        .catalog_mut()
        .unwrap()
        .set("MarkInfo", dictionary! { "Marked" => true });
    let link = document.add_object(dictionary! {
        "Type" => "Annot",
        "Subtype" => "Link",
        "Rect" => rectangle([30, 106, 77, 172]),
        "Dest" => vec![Object::Reference(pages[&3]), Object::Name(b"Fit".to_vec())],
    });
    document
        .get_dictionary_mut(pages[&1])
        .unwrap()
        .set("Annots", vec![Object::Reference(link)]);
    let mut updated = Vec::new();
    document.save_to(&mut updated).unwrap();
    let result = inspect_pdf_document(&updated, WORKING_BYTES).unwrap();
    assert_eq!(result.information.title.as_deref(), Some(title));
    assert_eq!(
        result.information.producer.as_deref(),
        Some("Native PDF fixture")
    );
    assert!(result.information.tagged);
    assert_eq!(result.information.byte_length, updated.len());
    let [link] = result.links.as_slice() else {
        panic!("expected one native link")
    };
    assert_eq!(link.source_index, 0);
    assert_eq!(link.bounds, [0.0, 0.1, 0.1, 0.2]);
    assert!(matches!(
        link.target,
        PdfLinkTarget::Page {
            source_index: 2,
            ..
        }
    ));
}

#[test]
fn native_search_and_raster_use_the_same_moved_page_geometry() {
    let source = nested_source_pdf();
    let mut search = PdfSearch::new(
        source.clone(),
        "PAGE",
        false,
        true,
        WORKING_BYTES,
        OUTPUT_BYTES,
    )
    .unwrap();
    search.scan_page(PdfSearchPage::new(2, 90)).unwrap();
    let result = search.finish();
    assert!(!result.truncated);
    let [hit] = result.matches.as_slice() else {
        panic!("expected a match on the source text layer")
    };
    assert_eq!(hit.text, "page");
    assert_eq!(hit.source_index, 2);
    let [rectangle] = hit.rectangles.as_slice() else {
        panic!("expected geometrical text location")
    };
    assert!(rectangle.width > 0.0 && rectangle.height > 0.0);
    assert!(rectangle.x > 0.5 && rectangle.y < 0.3);

    let mut search = PdfSearch::new(
        source.clone(),
        "PAGE",
        true,
        true,
        WORKING_BYTES,
        OUTPUT_BYTES,
    )
    .unwrap();
    search.scan_page(PdfSearchPage::new(2, 90)).unwrap();
    assert!(search.finish().matches.is_empty());

    let raster = render_pdf_page(
        Some(source),
        &PdfPageSpec::new(Some(2), 590.0, 770.0, 90),
        72,
        true,
        WORKING_BYTES,
        OUTPUT_BYTES,
    )
    .unwrap();
    assert!(raster.width > raster.height);
    assert_eq!(
        raster.pixels.len(),
        raster.width as usize * raster.height as usize * 4
    );
    assert!(
        raster
            .pixels
            .chunks_exact(4)
            .any(|pixel| pixel[0] < 200 && pixel[3] == 255)
    );
}
