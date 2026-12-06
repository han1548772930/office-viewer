//! Preserved XLSX cell/value metadata, with source-scoped indexes across clipboard moves.
//! The XML remains the format source; it does not become a second formula engine.

#[path = "native_cell_metadata_merge.rs"]
mod merge;
#[path = "native_cell_metadata_part.rs"]
mod part;
#[path = "native_cell_metadata_projection.rs"]
mod projection;
#[path = "native_cell_metadata_projection_resources.rs"]
mod projection_resources;
#[path = "native_cell_metadata_projection_tables.rs"]
mod projection_tables;
#[path = "native_cell_metadata_source.rs"]
mod source;

pub use part::MetadataPart;
pub use projection::{CellMetadataIndexProjection, CellMetadataProjection, project};
pub use source::{CellMetadataBinding, CellMetadataCatalog, CellMetadataSource};
pub use source::{MAX_SOURCE_BYTES, MAX_SOURCES, MAX_TOTAL_SOURCE_BYTES, MAX_TOTAL_RESOURCE_BYTES};
