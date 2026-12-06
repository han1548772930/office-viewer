#[cfg(test)]
mod chart_sheet_roundtrip_tests;
mod chart_sheet_sidecar;
mod conditional_format_sidecar;
mod delimited;
mod document_block_extraction;
mod document_bookmarks;
mod document_comment_notes;
#[cfg(test)]
mod document_compatibility_tests;
mod document_content_controls;
mod document_custom_xml;
#[cfg(test)]
mod document_custom_xml_roundtrip_tests;
mod document_embeds;
#[cfg(test)]
mod document_format_roundtrip_tests;
mod document_format_sidecar;
mod document_glossary;
#[cfg(test)]
mod document_glossary_roundtrip_tests;
#[cfg(test)]
mod document_mail_merge_roundtrip_tests;
mod document_mail_merge;
mod document_math;
#[cfg(test)]
mod document_math_roundtrip_tests;
mod document_media_budget;
mod document_native_embeds;
mod document_native_watermark;
mod document_native_xml;
mod document_notes;
#[cfg(test)]
mod document_numbering_roundtrip_tests;
mod document_paragraph_source;
mod document_sdt_projection;
mod document_shapes;
mod office_ink;
mod office_vml;
mod office_vml_geometry;
#[cfg(test)]
mod office_vml_roundtrip_tests;
#[cfg(test)]
mod document_shapes_roundtrip_tests;
mod document_snapshot;
mod document_story_owners;
#[cfg(test)]
mod document_story_roundtrip_tests;
mod document_story_source;
mod document_table_merges;
#[cfg(test)]
mod document_table_roundtrip_tests;
mod document_table_sidecar;
mod document_text_fields;
#[cfg(test)]
mod document_text_fields_roundtrip_tests;
mod document_watermark;
mod embedded_office_input;
#[cfg(test)]
mod formula_calendar_roundtrip_tests;
mod formula_calendar_sidecar;
mod model;
mod native_signature_source;
mod native_chart;
#[cfg(test)]
mod native_chart_roundtrip_tests;
#[cfg(test)]
mod office_embed_roundtrip_tests;
mod parser;
mod pivot_sidecar;
#[cfg(test)]
mod sheet_cell_protection_roundtrip_tests;
mod sheet_chart_source;
mod sheet_dimension_sidecar;
mod sheet_dimensions;
#[cfg(test)]
mod sheet_dimensions_roundtrip_tests;
mod sheet_filter_color;
mod sheet_filter_import;
#[cfg(test)]
mod sheet_filter_roundtrip_tests;
#[cfg(test)]
mod sheet_font_script_roundtrip_tests;
mod sheet_formula_source;
mod sheet_images;
mod sheet_native_embeds;
mod sheet_external_links;
mod sheet_cell_notes;
mod sheet_cell_threads;
mod sheet_native_protection;
#[cfg(test)]
mod sheet_outline_roundtrip_tests;
mod sheet_outline_sidecar;
#[cfg(test)]
mod sheet_print_roundtrip_tests;
mod sheet_print_sidecar;
#[cfg(test)]
mod sheet_rich_link_roundtrip_tests;
mod sheet_rich_links;
mod sheet_shapes;
#[cfg(test)]
mod sheet_shapes_roundtrip_tests;
mod sheet_smart_art;
#[cfg(test)]
mod sheet_validation_roundtrip_tests;
#[cfg(test)]
mod sheet_watermark_roundtrip_tests;
mod sheet_watermark_sidecar;
mod sheet_xml_data_source;
mod smart_art_package;
mod sparkline_sidecar;
mod story_fields;
mod table_sidecar;
mod validation_sidecar;
#[cfg(target_arch = "wasm32")]
mod wasm_api;
mod workbook_reader;
#[path = "sparkline_parts.rs"]
mod xlsx_color_resources;
mod xlsx_parts;
mod workbook_revisions;
mod spreadsheetml;
mod xml_data;
mod xml_data_currency;
#[cfg(test)]
mod xml_data_tests;
mod xml_data_value;

pub use document_snapshot::{DocumentSnapshotNormalization, normalize_document_snapshot_bytes};
pub use model::{
    DocumentModel, ParseEnvelope, ParseError, ParseErrorCode, ParseFailure, ParseStats,
    ParserDiagnostics, SCHEMA_VERSION,
};
pub use parser::{parse_document_bytes, parse_excel_bytes, parse_office_bytes};
#[cfg(target_arch = "wasm32")]
pub use wasm_api::{normalize_document_snapshot, parse_document, parse_excel, parse_office};

#[cfg(test)]
mod sheet_native_protection_roundtrip_tests;
