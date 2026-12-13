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
fn blank_page_can_inherit_a_source_frame_without_importing_its_objects() {
    let mut document =
        Document::load_mem(&nested_source_pdf()).expect("read inherited page fixture");
    let pages = document.get_pages();
    let template = pages[&1];
    let original_contents = document.get_page_contents(template);
    let page = document
        .get_dictionary_mut(template)
        .expect("template page");
    page.set("UserUnit", Object::Real(1.25));
    page.set("TrimBox", rectangle([35, 45, 480, 680]));
    page.set("BleedBox", rectangle([32, 42, 490, 690]));
    page.set("ArtBox", rectangle([40, 50, 470, 670]));
    let mut bytes = Vec::new();
    document
        .save_to(&mut bytes)
        .expect("write the mixed-box fixture");

    let mut blank = PdfPageSpec::new(None, 587.5, 825.0, 270);
    blank.blank_frame_source_index = Some(0);
    let result = write_pdf(Some(&bytes), &[blank.clone()], WORKING_BYTES, OUTPUT_BYTES)
        .expect("materialize only the inserted blank page");
    assert_eq!(geometries(&result), [(587.5, 825.0, 270)]);
    let reopened = Document::load_mem(&result).expect("reopen exported page");
    let id = reopened.get_pages()[&1];
    let page = reopened.get_dictionary(id).expect("find the blank page");
    for (name, expected) in [
        (b"MediaBox".as_slice(), [0.0, 0.0, 610.0, 810.0]),
        (b"CropBox".as_slice(), [30.0, 40.0, 500.0, 700.0]),
        (b"TrimBox".as_slice(), [35.0, 45.0, 480.0, 680.0]),
        (b"BleedBox".as_slice(), [32.0, 42.0, 490.0, 690.0]),
        (b"ArtBox".as_slice(), [40.0, 50.0, 470.0, 670.0]),
    ] {
        assert_eq!(box_coordinates(&reopened, page, name), expected);
    }
    assert!(
        !page.has(b"Contents") && !page.has(b"Annots"),
        "the new leaf contains only the source frame"
    );
    assert!(
        entry(&reopened, page, b"Resources")
            .as_dict()
            .expect("blank resources")
            .is_empty(),
        "the new page must not import the source resources"
    );
    assert!(
        original_contents
            .iter()
            .all(|id| !reopened.objects.contains_key(id)),
        "writing the template geometry does not retain its content streams"
    );

    blank.width += 1.0;
    assert!(
        write_pdf(Some(&bytes), &[blank], WORKING_BYTES, OUTPUT_BYTES).is_err(),
        "inherited frames cannot silently replace a conflicting planned page size"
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
fn native_page_organization_preserves_destination_identity_and_releases_omitted_pages() {
    for indirect in [false, true] {
        check_organized_destinations(indirect);
    }
}

fn check_organized_destinations(indirect: bool) {
    let mut document = Document::load_mem(&nested_source_pdf()).expect("read the source fixture");
    let pages = document.get_pages();
    let omitted = pages[&2];
    let omitted_streams = document.get_page_contents(omitted);
    let fit = |page: Object| vec![page, Object::from("Fit")];
    let fit_h = document.add_object(Object::from("FitH"));
    let local_action = document.add_object(Object::from("GoTo"));
    let operand = |d: &mut Document, value: Object| {
        if indirect {
            let first = d.add_object(value);
            Object::Reference(d.add_object(Object::Reference(first)))
        } else {
            value
        }
    };
    let numeric_last = operand(&mut document, Object::Integer(2));
    let numeric_first = operand(&mut document, Object::Integer(0));
    let omitted_ref = operand(&mut document, Object::Reference(omitted));
    let action_type = operand(&mut document, Object::Reference(local_action));
    let original_destination = vec![
        numeric_last.clone(),
        Object::Reference(fit_h),
        Object::Integer(570),
    ];
    let shared_destination = document.add_object(original_destination.clone());
    let local_use = operand(&mut document, Object::Reference(shared_destination));
    let remote_action = document.add_object(dictionary! {
        "S" => "GoToR", "D" => shared_destination, "F" => Object::string_literal("other.pdf")
    });
    let explicit = document.add_object(dictionary! {
        "Title" => Object::string_literal("Explicit"),
        "A" => dictionary! { "S" => action_type, "D" => local_use },
    });
    let named = document.add_object(dictionary! {
        "Title" => Object::string_literal("Named"), "Dest" => "chapter", "Next" => explicit,
    });
    let edge = document.add_object(dictionary! {
        "Type" => "Annot", "Subtype" => "Link", "Rect" => rectangle([40, 60, 80, 96]),
        "Dest" => vec![omitted_ref, Object::from("Fit")], "A" => remote_action,
    });
    let first = document
        .get_dictionary_mut(pages[&1])
        .expect("read the first page");
    first
        .get_mut(b"Annots")
        .expect("read page annotations")
        .as_array_mut()
        .expect("annotation list")
        .push(edge.into());
    let named_values = document.add_object(dictionary! {
        "Names" => vec![Object::string_literal("omitted"), Object::Array(fit(omitted.into()))]
    });
    let catalog = document.catalog_mut().expect("read the document catalog");
    catalog.set("Outlines", dictionary! { "First" => named });
    catalog.set(
        "Dests",
        dictionary! { "chapter" => dictionary! {
            "D" => fit(numeric_last), "Extension" => Object::string_literal("Retained value")
        } },
    );
    catalog.set(
        "Names",
        dictionary! {
            "Dests" => dictionary! { "Kids" => vec![Object::Reference(named_values)] },
            "EmbeddedFiles" => dictionary! { "Names" => Vec::<Object>::new() },
        },
    );
    catalog.set("OpenAction", fit(numeric_first));
    let mut source = Vec::new();
    document
        .save_to(&mut source)
        .expect("write the native destination fixture");
    assert!(
        inspect_pdf_document(&source, WORKING_BYTES)
            .expect("inspect original PDF")
            .outline
            .iter()
            .all(|item| item.source_index == Some(2)),
        "both bookmarks initially address the last page"
    );

    let edited = write_pdf(
        Some(&source),
        &[
            PdfPageSpec::new(Some(2), 590.0, 770.0, 180),
            PdfPageSpec::new(Some(0), 470.0, 660.0, 270),
        ],
        WORKING_BYTES,
        OUTPUT_BYTES,
    )
    .expect("extract two source pages in reversed order");
    let info = inspect_pdf_document(&edited, WORKING_BYTES).expect("reopen the extracted PDF");
    assert!(
        info.outline.iter().all(|item| item.source_index == Some(0)),
        "both bookmarks follow the moved page by its original identity"
    );
    assert!(
        info.links.is_empty(),
        "an omitted local target must not activate the shadowed action"
    );

    let edited = Document::load_mem(&edited).expect("read the extracted native objects");
    let catalog = edited.catalog().expect("read the reopened catalog");
    assert_eq!(
        entry(&edited, catalog, b"OpenAction")
            .as_array()
            .expect("read the local open action"),
        &fit(pages[&1].into())
    );
    let destinations = entry(&edited, catalog, b"Dests")
        .as_dict()
        .expect("read the original destination names");
    let declaration = entry(&edited, destinations, b"chapter")
        .as_dict()
        .expect("lookup the original chapter name");
    assert_eq!(
        entry(&edited, declaration, b"D")
            .as_array()
            .expect("read chapter destination"),
        &fit(pages[&3].into())
    );
    assert_eq!(
        entry(&edited, declaration, b"Extension").as_str().ok(),
        Some(b"Retained value".as_slice())
    );
    assert_eq!(
        entry(
            &edited,
            edited
                .get_dictionary(named)
                .expect("read the original named bookmark"),
            b"Dest"
        )
        .as_name()
        .ok(),
        Some(b"chapter".as_slice())
    );
    let explicit = edited
        .get_dictionary(explicit)
        .expect("read the reordered local action");
    let action = entry(&edited, explicit, b"A")
        .as_dict()
        .expect("read local GoTo");
    assert_eq!(
        entry(&edited, action, b"D")
            .as_array()
            .expect("read local FitH destination"),
        &vec![
            Object::Reference(pages[&3]),
            Object::Reference(fit_h),
            Object::Integer(570),
        ]
    );
    let action = edited
        .get_dictionary(remote_action)
        .expect("read the retained separate remote action");
    assert_eq!(
        entry(&edited, action, b"D")
            .as_array()
            .expect("read untouched remote destination"),
        &original_destination
    );
    let names = entry(&edited, catalog, b"Names")
        .as_dict()
        .expect("read the other name tree categories");
    assert!(
        names.has(b"EmbeddedFiles"),
        "other categories must survive destination rewriting"
    );
    assert!(
        !edited.objects.contains_key(&omitted),
        "the named destination must not retain the omitted native page"
    );
    assert!(
        omitted_streams
            .iter()
            .all(|id| !edited.objects.contains_key(id)),
        "no content stream owned only by the omitted page is written out"
    );
}

#[test]
fn reordered_native_pdf_retains_prefix_and_source_label_numbers() {
    let mut document = Document::load_mem(&nested_source_pdf()).expect("read the source fixture");
    let leaf = document.add_object(dictionary! {
        "Nums" => vec![0.into(), Object::Dictionary(dictionary! { "S" => "r", "P" => Object::string_literal("front-") }),
            2.into(), Object::Dictionary(dictionary! { "P" => Object::string_literal("cover") })]
    });
    document.catalog_mut().expect("source catalog").set(
        "PageLabels",
        dictionary! { "Kids" => vec![Object::Reference(leaf)] },
    );
    let mut source = Vec::new();
    document
        .save_to(&mut source)
        .expect("save the labeled source");
    let edited = write_pdf(
        Some(&source),
        &[
            PdfPageSpec::new(Some(2), 590.0, 770.0, 180),
            PdfPageSpec::new(Some(1), 400.0, 650.0, 90),
            PdfPageSpec::new(None, 200.0, 300.0, 0),
        ],
        WORKING_BYTES,
        OUTPUT_BYTES,
    )
    .expect("reorder, extract and insert a blank page");
    let reopened = Document::load_mem(&edited).expect("reopen the labeled file");
    let labels = entry(
        &reopened,
        reopened.catalog().expect("output catalog"),
        b"PageLabels",
    )
    .as_dict()
    .expect("native label tree");
    assert_eq!(
        entry(&reopened, labels, b"Nums")
            .as_array()
            .expect("label ranges"),
        &vec![
            0.into(),
            Object::Dictionary(dictionary! { "P" => Object::string_literal("cover") }),
            1.into(),
            Object::Dictionary(
                dictionary! { "S" => "r", "P" => Object::string_literal("front-"), "St" => 2 }
            ),
            2.into(),
            Object::Dictionary(dictionary! { "S" => "D", "St" => 3 }),
        ],
        "PDF page labels follow original page identity, and the blank page receives its physical number"
    );
}

#[test]
fn searchable_page_number_preserves_the_extracted_pages_native_label() {
    let mut document = Document::load_mem(&nested_source_pdf()).expect("read the source fixture");
    let prefix = lopdf::text_string("附录-");
    let indirect_prefix = document.add_object(prefix.clone());
    let label = document.add_object(dictionary! { "S" => "A", "P" => indirect_prefix, "St" => 27 });
    let leaf =
        document.add_object(dictionary! { "Nums" => vec![0.into(), Object::Reference(label)] });
    document.catalog_mut().expect("source catalog").set(
        "PageLabels",
        dictionary! { "Kids" => vec![Object::Reference(leaf)] },
    );
    let mut source = Vec::new();
    document
        .save_to(&mut source)
        .expect("save the native labels");

    let identity = "office-page-number-12345678-1234-5678-9234-123456789abc";
    let mut page = PdfPageSpec::new(Some(1), 400.0, 650.0, 90);
    page.content_objects = Some(vec![
        serde_json::from_value(serde_json::json!({
            "id": identity, "kind": "text", "text": "XLII", "angle": 0,
            "bounds": [577.0 / 650.0, 366.5 / 400.0, 632.0 / 650.0, 382.0 / 400.0],
            "fill": null, "stroke": null, "lineWidth": 0, "fontName": "Helvetica",
            "fontSize": 10, "bold": false, "italic": false, "textColor": [0, 0, 0],
            "alignment": "right", "wrap": false, "direction": "ltr", "basisRotation": 90
        }))
        .expect("build a native field using its displayed CropBox dimensions"),
    ]);
    let edited = write_pdf(Some(&source), &[page], WORKING_BYTES, OUTPUT_BYTES)
        .expect("save a numbered extract of the rotated native page");

    let inspected = inspect_pdf_document(&edited, WORKING_BYTES).expect("reopen authored objects");
    assert_eq!(
        inspected.information.page_labels.as_ref().unwrap(),
        &["附录-BB"]
    );
    // Native import can also expose the source page's existing editable marks.
    let mut matching = inspected.content_objects.iter().filter(|entry| entry.object.id == identity);
    let number = matching.next().expect("expected the native page number");
    assert!(matching.next().is_none(), "page number is unique");
    assert_eq!(number.object.id, identity);
    assert_eq!(number.object.basis_rotation, Some(90));
    assert!(
        (number.object.bounds[2] - 632.0 / 650.0).abs() < 1e-6,
        "right inset survives"
    );
    assert!(
        (number.object.bounds[3] - 382.0 / 400.0).abs() < 1e-6,
        "bottom inset survives"
    );

    let reopened = Document::load_mem(&edited).expect("read saved native page labels");
    let labels = entry(
        &reopened,
        reopened.catalog().expect("output catalog"),
        b"PageLabels",
    )
    .as_dict()
    .expect("read the native number tree");
    let anchored = entry(&reopened, labels, b"Nums")
        .as_array()
        .expect("read label runs");
    let [first, dictionary] = anchored.as_slice() else {
        panic!("expected one label at the extract's first page");
    };
    assert_eq!(first.as_i64().expect("read first index"), 0);
    let dictionary = dictionary
        .as_dict()
        .expect("read preserved label dictionary");
    assert_eq!(
        entry(&reopened, dictionary, b"S")
            .as_name()
            .expect("read style"),
        b"A"
    );
    assert_eq!(entry(&reopened, dictionary, b"P"), &prefix);
    assert_eq!(
        entry(&reopened, dictionary, b"St")
            .as_i64()
            .expect("read start"),
        28
    );

    let mut search = PdfSearch::new(edited, "XLII", true, true, WORKING_BYTES, OUTPUT_BYTES)
        .expect("create a native field text query");
    search
        .scan_page(PdfSearchPage::new(0, 90))
        .expect("search the rotated extract");
    let hits = search.finish().matches;
    assert_eq!(hits.len(), 1);
    let bounds = hits[0].rectangles[0];
    assert!((577.0 / 650.0..632.0 / 650.0).contains(&(bounds.x + bounds.width / 2.0)));
    assert!((366.5 / 400.0..382.0 / 400.0).contains(&(bounds.y + bounds.height / 2.0)));
}

#[test]
fn native_search_preserves_literal_spaces() {
    for (query, expected) in [(" page ", 1), (" page  ", 0), (" ", 2)] {
        let mut search = PdfSearch::new(
            nested_source_pdf(),
            query,
            true,
            false,
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("create a literal query on 'Last page text'");
        search.scan_page(PdfSearchPage::new(2, 0)).unwrap();
        let matches = search.finish().matches;
        assert_eq!(matches.len(), expected);
        assert!(matches.iter().all(|hit| hit.text == query));
    }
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
