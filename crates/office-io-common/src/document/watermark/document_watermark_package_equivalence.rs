//! Bounded, path-independent comparison of a complete native Word resource graph.

#[path = "document_watermark_package_graph.rs"]
mod graph;
#[path = "document_watermark_package_styles.rs"]
pub(crate) mod styles;
#[path = "document_watermark_package_xml.rs"]
pub(crate) mod xml;

pub use graph::{VerifiedPackage, verify};
#[path = "document_watermark_projection_fields.rs"]
mod fields;
#[path = "document_watermark_projection_inverse.rs"]
mod inverse;
#[path = "document_watermark_projection_mapping.rs"]
mod mapping;
#[path = "document_watermark_package_markup.rs"]
mod markup;
#[path = "document_watermark_projection_normalization.rs"]
mod normalization;

pub use inverse::invert_projection;
