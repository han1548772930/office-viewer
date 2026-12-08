use std::io::{Cursor, Read};

use lopdf::{Dictionary, Document, Object, Stream, dictionary};
use office_pdf::{
    PdfError, PdfImageArchive, PdfImageDownloadFormat, PdfImageDownloadOptions,
    PdfImageDownloadPage, PdfPageSpec, PdfSearchPage, PdfTextDownload, download_pdf_image,
    download_pdf_images_zip, download_pdf_text,
};
use zip::ZipArchive;

const WORKING_BYTES: usize = 16 * 1024 * 1024;
const OUTPUT_BYTES: usize = 256 * 1024;

fn source() -> Vec<u8> {
    let mut document = Document::with_version("1.7");
    let pages = document.new_object_id();
    let font = document.add_object(dictionary! {
        "Type" => "Font",
        "Subtype" => "Type1",
        "BaseFont" => "Courier",
        "Encoding" => "WinAnsiEncoding",
    });
    let resources = document.add_object(dictionary! { "Font" => dictionary! { "F1" => font } });
    let first_content = document.add_object(Stream::new(
        Dictionary::new(),
        b"BT /F1 12 Tf 4 30 Td (ABCDEFGHIJ) Tj ET".to_vec(),
    ));
    let second_content = document.add_object(Stream::new(
        Dictionary::new(),
        b"0 0 1 rg 0 0 90 60 re f 0 0 0 rg BT /F1 12 Tf 4 30 Td (Second) Tj ET".to_vec(),
    ));
    let first = document.add_object(dictionary! {
        "Type" => "Page",
        "Parent" => pages,
        "CropBox" => vec![0.into(), 0.into(), 31.into(), 60.into()],
        "Contents" => first_content,
    });
    let second = document.add_object(dictionary! {
        "Type" => "Page",
        "Parent" => pages,
        "Contents" => second_content,
    });
    document.objects.insert(
        pages,
        dictionary! {
            "Type" => "Pages",
            "Count" => 2,
            "Kids" => vec![Object::Reference(first), Object::Reference(second)],
            "MediaBox" => vec![0.into(), 0.into(), 90.into(), 60.into()],
            "Resources" => resources,
        }
        .into(),
    );
    let catalog = document.add_object(dictionary! { "Type" => "Catalog", "Pages" => pages });
    document.trailer.set("Root", catalog);
    let mut bytes = Vec::new();
    document
        .save_to(&mut bytes)
        .expect("serialize the PDF fixture");
    bytes
}

fn decode_png(bytes: &[u8]) -> (u32, u32, Vec<u8>) {
    let decoder = png::Decoder::new(Cursor::new(bytes));
    let mut reader = decoder.read_info().expect("open encoded PNG");
    let size = reader.output_buffer_size().expect("read PNG output size");
    let mut pixels = vec![0; size];
    let frame = reader.next_frame(&mut pixels).expect("decode PNG pixels");
    assert_eq!(frame.buffer_size(), size, "PNG returned a complete frame");
    assert_eq!(
        frame.color_type,
        png::ColorType::Rgba,
        "PNG preserves alpha"
    );
    (frame.width, frame.height, pixels)
}

#[test]
fn txt_download_follows_selection_order_and_visible_crop() {
    let pages = [PdfSearchPage::new(1, 0), PdfSearchPage::new(0, 90)];
    let text = download_pdf_text(source(), &pages, WORKING_BYTES, OUTPUT_BYTES)
        .expect("download the selected pages as text");
    assert_eq!(
        text, b"Second\x0cABCD",
        "visible glyphs follow the selected order and keep a page break",
    );
}

#[test]
fn failed_txt_append_preserves_completed_pages() {
    let mut text = PdfTextDownload::new(source(), WORKING_BYTES, 6)
        .expect("allocate the text download within a six-byte output budget");
    text.append_page(PdfSearchPage::new(1, 0))
        .expect("the first page fits exactly");
    assert!(
        matches!(
            text.append_page(PdfSearchPage::new(0, 0)),
            Err(PdfError::Limit)
        ),
        "the following page exceeds the text output budget",
    );
    assert_eq!(text.finish(), b"Second", "preserve the completed page");
}

#[test]
fn single_png_and_jpeg_round_trip_rotation_and_pixels() {
    let page = PdfPageSpec::new(Some(1), 90.0, 60.0, 90);
    let png_options = PdfImageDownloadOptions::new(PdfImageDownloadFormat::Png, 72, true);
    let png = download_pdf_image(
        Some(source()),
        &page,
        png_options,
        WORKING_BYTES,
        OUTPUT_BYTES,
    )
    .expect("encode the selected page as PNG");
    let (width, height, pixels) = decode_png(&png);
    assert_eq!(
        (width, height),
        (60, 90),
        "respect the pending quarter turn"
    );
    assert_eq!(&pixels[..4], &[0, 0, 255, 255], "preserve the painted page");

    let mut jpeg_options = PdfImageDownloadOptions::new(PdfImageDownloadFormat::Jpg, 72, false);
    jpeg_options.quality = Some(95);
    let jpeg = download_pdf_image(
        Some(source()),
        &page,
        jpeg_options,
        WORKING_BYTES,
        OUTPUT_BYTES,
    )
    .expect("encode the selected page as JPEG");
    let mut decoder = jpeg_decoder::Decoder::new(Cursor::new(jpeg));
    let pixels = decoder.decode().expect("decode exported JPEG");
    let info = decoder.info().expect("read JPEG dimensions");
    assert_eq!(
        (info.width, info.height),
        (60, 90),
        "respect the pending quarter turn"
    );
    assert!(
        pixels[0] < 10 && pixels[1] < 10 && pixels[2] > 245,
        "JPEG pixels retain the painted blue background",
    );
}

#[test]
fn image_archive_keeps_page_numbers_and_bounds_the_central_directory() {
    let pages = [
        PdfImageDownloadPage::new(PdfPageSpec::new(Some(1), 90.0, 60.0, 90), 11),
        PdfImageDownloadPage::new(PdfPageSpec::new(Some(0), 31.0, 60.0, 0), 3),
    ];
    let options = PdfImageDownloadOptions::new(PdfImageDownloadFormat::Png, 72, false);
    let bytes = download_pdf_images_zip(source(), &pages, options, WORKING_BYTES, OUTPUT_BYTES)
        .expect("write both selected page images in one archive");
    let length = bytes.len();
    let mut zip = ZipArchive::new(Cursor::new(bytes)).expect("reopen the image archive");
    assert_eq!(zip.len(), 2, "only the selected pages are present");
    for (index, (name, dimensions)) in [("page-11.png", (60, 90)), ("page-3.png", (31, 60))]
        .into_iter()
        .enumerate()
    {
        let mut entry = zip.by_index(index).expect("open a selected page image");
        assert_eq!(
            entry
                .name()
                .expect("decode generated ZIP entry name")
                .as_ref(),
            name,
            "preserve archive order and editor page number"
        );
        let mut data = Vec::new();
        entry.read_to_end(&mut data).expect("read the selected PNG");
        let (width, height, _) = decode_png(&data);
        assert_eq!(
            (width, height),
            dimensions,
            "use visible crop and page rotation"
        );
    }

    let mut archive = PdfImageArchive::new(source(), options, WORKING_BYTES, length - 1)
        .expect("prepare an archive with a one-byte shortage");
    for page in &pages {
        archive.append_page(page).expect("both image entries fit");
    }
    assert!(
        matches!(archive.finish(), Err(PdfError::Limit)),
        "the central directory must fit within the same output budget",
    );
}
