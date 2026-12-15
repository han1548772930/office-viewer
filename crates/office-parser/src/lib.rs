#[cfg(test)]
#[path = "drawing/chart/chart_sheet_roundtrip_tests.rs"]
mod chart_sheet_roundtrip_tests;
#[path = "drawing/chart/chart_sheet_sidecar.rs"]
mod chart_sheet_sidecar;
#[path = "spreadsheet/conditional_format_sidecar.rs"]
mod conditional_format_sidecar;
#[path = "data/delimited.rs"]
mod delimited;
#[path = "document/document_block_extraction.rs"]
mod document_block_extraction;
#[path = "document/document_bookmarks.rs"]
mod document_bookmarks;
#[path = "document/document_comment_notes.rs"]
mod document_comment_notes;
#[cfg(test)]
#[path = "document/document_compatibility_tests.rs"]
mod document_compatibility_tests;
#[path = "document/forms/document_content_controls.rs"]
mod document_content_controls;
#[path = "document/forms/document_custom_xml.rs"]
mod document_custom_xml;
#[cfg(test)]
#[path = "document/forms/document_custom_xml_roundtrip_tests.rs"]
mod document_custom_xml_roundtrip_tests;
#[path = "embedding/document_embeds.rs"]
mod document_embeds;
#[cfg(test)]
#[path = "document/forms/document_format_roundtrip_tests.rs"]
mod document_format_roundtrip_tests;
#[path = "document/forms/document_format_sidecar.rs"]
mod document_format_sidecar;
#[path = "document/document_glossary.rs"]
mod document_glossary;
#[cfg(test)]
#[path = "document/document_glossary_roundtrip_tests.rs"]
mod document_glossary_roundtrip_tests;
#[cfg(test)]
#[path = "document/document_mail_merge_roundtrip_tests.rs"]
mod document_mail_merge_roundtrip_tests;
#[path = "document/document_mail_merge.rs"]
mod document_mail_merge;
#[path = "document/document_math.rs"]
mod document_math;
#[cfg(test)]
#[path = "document/document_math_roundtrip_tests.rs"]
mod document_math_roundtrip_tests;
#[path = "document/drawing/document_media_budget.rs"]
mod document_media_budget;
#[path = "embedding/ole_canvas_preview.rs"]
mod ole_canvas_preview;
#[path = "embedding/ole_vector_preview.rs"]
mod ole_vector_preview;
#[path = "embedding/document_native_embeds.rs"]
mod document_native_embeds;
#[path = "document/watermark/document_native_watermark.rs"]
mod document_native_watermark;
#[path = "document/document_native_xml.rs"]
mod document_native_xml;
#[path = "document/notes/document_notes.rs"]
mod document_notes;
#[cfg(test)]
#[path = "document/formatting/document_numbering_roundtrip_tests.rs"]
mod document_numbering_roundtrip_tests;
#[path = "document/formatting/document_paragraph_source.rs"]
mod document_paragraph_source;
#[path = "document/forms/document_sdt_projection.rs"]
mod document_sdt_projection;
#[path = "document/drawing/document_shapes.rs"]
mod document_shapes;
#[path = "drawing/office_ink.rs"]
mod office_ink;
#[path = "drawing/office_vml.rs"]
mod office_vml;
#[path = "drawing/office_vml_geometry.rs"]
mod office_vml_geometry;
#[cfg(test)]
#[path = "drawing/office_vml_roundtrip_tests.rs"]
mod office_vml_roundtrip_tests;
#[cfg(test)]
#[path = "document/drawing/document_shapes_roundtrip_tests.rs"]
mod document_shapes_roundtrip_tests;
#[path = "document/document_snapshot.rs"]
mod document_snapshot;
#[path = "document/document_story_owners.rs"]
mod document_story_owners;
#[cfg(test)]
#[path = "document/document_story_roundtrip_tests.rs"]
mod document_story_roundtrip_tests;
#[path = "document/document_story_source.rs"]
mod document_story_source;
#[path = "document/review/document_table_merges.rs"]
mod document_table_merges;
#[cfg(test)]
#[path = "document/review/document_table_roundtrip_tests.rs"]
mod document_table_roundtrip_tests;
#[path = "document/review/document_table_sidecar.rs"]
mod document_table_sidecar;
#[path = "document/document_text_fields.rs"]
mod document_text_fields;
#[cfg(test)]
#[path = "document/document_text_fields_roundtrip_tests.rs"]
mod document_text_fields_roundtrip_tests;
#[path = "document/watermark/document_watermark.rs"]
mod document_watermark;
#[path = "pipeline/embedded_office_input.rs"]
mod embedded_office_input;
#[cfg(test)]
#[path = "spreadsheet/formula/formula_calendar_roundtrip_tests.rs"]
mod formula_calendar_roundtrip_tests;
#[path = "spreadsheet/formula/formula_calendar_sidecar.rs"]
mod formula_calendar_sidecar;
#[path = "pipeline/model.rs"]
mod model;
#[path = "signature/native_signature_source.rs"]
mod native_signature_source;
#[path = "drawing/chart/native_chart.rs"]
mod native_chart;
#[cfg(test)]
#[path = "drawing/chart/native_chart_roundtrip_tests.rs"]
mod native_chart_roundtrip_tests;
#[cfg(test)]
#[path = "embedding/office_embed_roundtrip_tests.rs"]
mod office_embed_roundtrip_tests;
#[path = "pipeline/parser.rs"]
mod parser;
#[path = "spreadsheet/tables/pivot_sidecar.rs"]
mod pivot_sidecar;
#[cfg(test)]
#[path = "spreadsheet/sheet_cell_protection_roundtrip_tests.rs"]
mod sheet_cell_protection_roundtrip_tests;
#[path = "drawing/chart/sheet_chart_source.rs"]
mod sheet_chart_source;
#[path = "spreadsheet/sheet_dimension_sidecar.rs"]
mod sheet_dimension_sidecar;
#[path = "spreadsheet/sheet_dimensions.rs"]
mod sheet_dimensions;
#[cfg(test)]
#[path = "spreadsheet/sheet_dimensions_roundtrip_tests.rs"]
mod sheet_dimensions_roundtrip_tests;
#[path = "spreadsheet/tables/sheet_filter_color.rs"]
mod sheet_filter_color;
#[path = "spreadsheet/tables/sheet_filter_import.rs"]
mod sheet_filter_import;
#[cfg(test)]
#[path = "spreadsheet/tables/sheet_filter_roundtrip_tests.rs"]
mod sheet_filter_roundtrip_tests;
#[cfg(test)]
#[path = "spreadsheet/sheet_font_script_roundtrip_tests.rs"]
mod sheet_font_script_roundtrip_tests;
#[path = "spreadsheet/formula/sheet_formula_source.rs"]
mod sheet_formula_source;
#[path = "spreadsheet/drawing/sheet_images.rs"]
mod sheet_images;
#[path = "spreadsheet/drawing/native_slicer_source.rs"]
mod native_slicer_source;
#[path = "embedding/sheet_native_embeds.rs"]
mod sheet_native_embeds;
#[path = "spreadsheet/formula/sheet_defined_name_attributes.rs"]
mod sheet_defined_name_attributes;
#[path = "spreadsheet/formula/sheet_external_links.rs"]
mod sheet_external_links;
#[path = "spreadsheet/sheet_cell_notes.rs"]
mod sheet_cell_notes;
#[path = "spreadsheet/sheet_cell_threads.rs"]
mod sheet_cell_threads;
#[path = "spreadsheet/sheet_native_protection.rs"]
mod sheet_native_protection;
#[cfg(test)]
#[path = "spreadsheet/sheet_outline_roundtrip_tests.rs"]
mod sheet_outline_roundtrip_tests;
#[path = "spreadsheet/sheet_outline_sidecar.rs"]
mod sheet_outline_sidecar;
#[cfg(test)]
#[path = "spreadsheet/sheet_print_roundtrip_tests.rs"]
mod sheet_print_roundtrip_tests;
#[path = "spreadsheet/sheet_print_sidecar.rs"]
mod sheet_print_sidecar;
#[cfg(test)]
#[path = "spreadsheet/sheet_rich_link_roundtrip_tests.rs"]
mod sheet_rich_link_roundtrip_tests;
#[path = "spreadsheet/sheet_rich_links.rs"]
mod sheet_rich_links;
#[path = "spreadsheet/drawing/sheet_shapes.rs"]
mod sheet_shapes;
#[cfg(test)]
#[path = "spreadsheet/drawing/sheet_shapes_roundtrip_tests.rs"]
mod sheet_shapes_roundtrip_tests;
#[path = "spreadsheet/drawing/sheet_smart_art.rs"]
mod sheet_smart_art;
#[cfg(test)]
#[path = "spreadsheet/sheet_validation_roundtrip_tests.rs"]
mod sheet_validation_roundtrip_tests;
#[cfg(test)]
#[path = "spreadsheet/drawing/sheet_watermark_roundtrip_tests.rs"]
mod sheet_watermark_roundtrip_tests;
#[path = "spreadsheet/drawing/sheet_watermark_sidecar.rs"]
mod sheet_watermark_sidecar;
#[path = "spreadsheet/sheet_xml_data_source.rs"]
mod sheet_xml_data_source;
#[path = "drawing/smart_art_package.rs"]
mod smart_art_package;
#[path = "spreadsheet/drawing/sparkline_sidecar.rs"]
mod sparkline_sidecar;
#[path = "document/story_fields.rs"]
mod story_fields;
#[path = "spreadsheet/tables/table_sidecar.rs"]
mod table_sidecar;
#[path = "spreadsheet/validation_sidecar.rs"]
mod validation_sidecar;
#[cfg(target_arch = "wasm32")]
#[path = "wasm/wasm_api.rs"]
mod wasm_api;
#[path = "spreadsheet/formats/workbook_style_catalog.rs"]
mod workbook_style_catalog;
#[path = "spreadsheet/formats/xlsx_blank_styles.rs"]
mod xlsx_blank_styles;
#[path = "spreadsheet/formats/workbook_reader.rs"]
mod workbook_reader;
#[path = "spreadsheet/drawing/sparkline_parts.rs"]
mod xlsx_color_resources;
#[path = "spreadsheet/formats/xlsx_parts.rs"]
mod xlsx_parts;
#[path = "spreadsheet/revisions/workbook_revisions.rs"]
mod workbook_revisions;
#[path = "spreadsheet/formats/spreadsheetml.rs"]
mod spreadsheetml;
#[path = "data/xml_data.rs"]
mod xml_data;
#[path = "data/xml_data_currency.rs"]
mod xml_data_currency;
#[cfg(test)]
#[path = "data/xml_data_tests.rs"]
mod xml_data_tests;
#[path = "data/xml_data_value.rs"]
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
#[path = "spreadsheet/sheet_native_protection_roundtrip_tests.rs"]
mod sheet_native_protection_roundtrip_tests;
