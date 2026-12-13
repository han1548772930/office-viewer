use std::fs;
use pdf_oxide::PdfDocument;
use pdf_oxide::rendering::{self, RenderOptions};

fn main() {
    let bytes = fs::read("../../tests/fixtures/pdf-native-import-editing/native-import.pdf").unwrap();
    let doc = PdfDocument::from_bytes(bytes).unwrap();
    let mut options = RenderOptions::with_dpi(144).as_raw();
    options.render_annotations = true;
    let image = rendering::render_page_fit(&doc, 0, 720, 1080, &options).unwrap();
    fs::write("../../native-pdf-oxide.rgba", &image.data).unwrap();
    println!("{}x{} {}", image.width, image.height, image.data.len());
}
