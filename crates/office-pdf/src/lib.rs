mod page_tree;
#[cfg(target_arch = "wasm32")]
mod wasm;

pub use page_tree::{PdfError, PdfPageGeometry, PdfPageSpec, inspect_pdf, write_pdf};
