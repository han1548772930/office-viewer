//! Bounded, path-independent comparison of a complete native Word resource graph.

#[path = "document_watermark_package_graph.rs"]
mod graph;
#[path = "document_watermark_package_styles.rs"]
pub(crate) mod styles;
#[path = "document_watermark_package_xml.rs"]
pub(crate) mod xml;

pub use graph::{VerifiedPackage, verify};
#[path = "document_watermark_package_markup.rs"]
mod markup;
