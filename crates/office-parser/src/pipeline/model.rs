use duke_pages::StructuredDocument;
use serde::{Deserialize, Serialize};
use serde_json::Value;

pub use office_io_common::document_legacy_source::{
    DocumentOfficeSourceOrigin as DocumentOfficeSourceOriginPayload,
    DocumentOfficeSourceOriginFormat,
    DocumentOfficeSourceResource as DocumentOfficeSourceResourcePayload,
};

pub const SCHEMA_VERSION: u32 = 1;

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ParseEnvelope {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_signatures: Option<crate::native_signature_source::NativeSignatureInfo>,
    pub schema_version: u32,
    pub parser_version: String,
    pub format: String,
    pub file_name: String,
    pub size: usize,
    pub model: String,
    pub payload: DocumentModel,
    pub diagnostics: ParserDiagnostics,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase", tag = "modelType", content = "data")]
pub enum DocumentModel {
    Spreadsheet(WorkbookPayload),
    Document(DocumentPayload),
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentPayload {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub document_compatibility:
        Option<office_io_common::document_compatibility::DocumentCompatibility>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub document_mail_merge_connection:
        Option<office_io_common::document_mail_merge::DocumentMailMergeConnection>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub document_revisions: Option<crate::parser::document_revisions::DocumentRevisionPayload>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub document_author_properties:
        Option<crate::parser::document_revisions::DocumentAuthorProperties>,
    #[serde(skip_serializing_if = "std::collections::BTreeMap::is_empty")]
    pub document_drawing_carrier_sources: std::collections::BTreeMap<String, Value>,
    #[serde(skip_serializing_if = "std::collections::BTreeMap::is_empty")]
    pub native_embedding_anchors:
        std::collections::BTreeMap<String, office_io_common::office_embed::EmbeddedAnchor>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub document_charts: Vec<Value>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub document_shapes: Vec<Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub document_drawing_state: Option<Value>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub native_document_drawings: Vec<Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub document_watermark: Option<Value>,
    #[serde(flatten)]
    pub document: StructuredDocument,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub default_tab_stop_twips: Option<i64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub numbering_definitions: Option<serde_json::Value>,
    pub section_layout: Vec<DocumentSectionLayoutPayload>,
    pub even_and_odd_headers: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub footnotes: Option<Vec<DocumentNotePayload>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub endnotes: Option<Vec<DocumentNotePayload>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub note_settings: Option<DocumentNoteSettingsPayload>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub comments: Option<Vec<DocumentCommentPayload>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub office_source: Option<DocumentOfficeSourcePayload>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub default_style: Option<DocumentDefaultStylePayload>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub document_toc_style_source: Option<crate::document_format_sidecar::DocumentTocStyleSource>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_field_source: Option<Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub custom_xml_parts: Option<Vec<office_io_common::document_custom_xml::DocumentCustomXmlPart>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_content_controls:
        Option<Vec<office_io_common::document_content_controls::NativeDocumentContentControl>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_oform_source: Option<Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_glossary: Option<office_io_common::document_drawing_package::Package>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub glossary_entries: Vec<crate::document_glossary::GlossaryEntry>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub glossary_numbering_definitions: Option<duke_pages::NumberingDefinitionSet>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub native_bookmarks: Vec<office_io_common::document_bookmarks::NativeDocumentBookmark>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_bookmark_source: Option<Value>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub dormant_story_owners: Vec<DocumentDormantStoryOwnerPayload>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_story_owner_source: Option<Value>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentDefaultStylePayload {
    pub version: u32,
    pub text: Option<duke_pages::TextStyle>,
    pub paragraph: Option<duke_pages::ParagraphStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub word_wrap: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub direction: Option<String>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentOfficeSourcePayload {
    pub version: u32,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub styles: Option<DocumentOfficeXmlPartPayload>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub theme: Option<DocumentOfficeXmlPartPayload>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub numbering: Option<office_io_common::document_numbering_source::DocumentNumberingSource>,
    /// A legal absent part differs from a declared part that could not be read.
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub resource_errors: Vec<String>,
    /// Original non-OOXML style resources remain separate from Word styles.
    /// DOC's styles.xml is generated from its binary tables, not source XML.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub origin: Option<DocumentOfficeSourceOriginPayload>,
    /// A DOCX's native Word parts remain current. Historical DOC/ODT resources
    /// read from the dedicated provenance part never become current origin.
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub legacy_origins: Vec<DocumentOfficeSourceOriginPayload>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentOfficeXmlPartPayload {
    pub part_name: String,
    pub xml: String,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentNotePayload {
    pub id: String,
    pub text: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub custom_mark: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub reference_text_style: Option<duke_pages::TextStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub show_body_reference: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub metadata: Option<Value>,
}

#[derive(Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentNoteSettingsPayload {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub footnote: Option<DocumentNoteSettingsKindPayload>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub endnote: Option<DocumentNoteSettingsKindPayload>,
}

#[derive(Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentNoteSettingsKindPayload {
    #[serde(flatten)]
    pub properties: office_io_common::document_note_source::DocumentNoteProperties,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub separator: Option<DocumentNoteDecorationPayload>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub continuation_separator: Option<DocumentNoteDecorationPayload>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub continuation_notice: Option<DocumentNoteDecorationPayload>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub dormant_decorations: Vec<DocumentNoteDecorationPayload>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentNoteDecorationPayload {
    pub text: String,
    pub decoration_source: Value,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub univer_note_decoration_source: Option<Value>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentCommentPayload {
    pub id: String,
    pub author: Option<String>,
    pub date: Option<String>,
    pub text: String,
    pub parent_id: Option<String>,
    pub resolved: Option<bool>,
    pub targets: Vec<DocumentCommentTargetPayload>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentCommentTargetPayload {
    pub node_id: String,
    pub part_name: String,
    pub story: String,
    pub start: Option<usize>,
    pub end: Option<usize>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub start_note_reference_count: Option<usize>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub end_note_reference_count: Option<usize>,
    pub offset_encoding: String,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentSectionLayoutPayload {
    pub margin_header: Option<f64>,
    pub margin_footer: Option<f64>,
    pub start_node_index: i64,
    pub section_properties_xml: Option<String>,
    pub different_first_page: bool,
    pub header_sections: Vec<DocumentStoryReferencePayload>,
    pub footer_sections: Vec<DocumentStoryReferencePayload>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub note_properties:
        Option<office_io_common::document_note_source::DocumentSectionNoteProperties>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub suppress_endnotes: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub geometry: Option<DocumentSectionGeometryPayload>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentSectionGeometryPayload {
    pub version: u8,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub grid_type: Option<u8>,
    /// Signed native units, kept distinct from public layout pixels.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub grid_char_space_4096: Option<i32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub grid_line_pitch_twips: Option<i32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub width: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub height: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub margin_top: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub margin_right: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub margin_bottom: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub margin_left: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub orientation: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub column_count: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub column_gap: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub column_separator: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub column_properties: Option<Vec<DocumentSectionColumnPayload>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub column_source: Option<Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub page_number_start: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub section_start: Option<String>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub unsupported_features: Vec<String>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentSectionColumnPayload {
    pub width: f64,
    pub padding_end: f64,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentStoryReferencePayload {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub story_text: Option<crate::story_fields::StoryText>,
    pub part_name: String,
    pub reference_type: Option<String>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub page_fields: Vec<String>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentDormantStoryOwnerPayload {
    pub section_index: usize,
    pub story: String,
    pub reference: DocumentStoryReferencePayload,
    pub source: office_io_common::document_story_owners::StoryOwner,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ParserDiagnostics {
    pub warnings: Vec<String>,
    pub errors: Vec<ParseError>,
    pub stats: ParseStats,
    pub capabilities: Vec<String>,
}

impl ParserDiagnostics {
    pub fn spreadsheet(workbook: &WorkbookPayload, warnings: Vec<String>) -> Self {
        let cell_count = workbook.sheets.iter().map(|sheet| sheet.cells.len()).sum();
        let formula_count = workbook
            .sheets
            .iter()
            .flat_map(|sheet| sheet.cells.iter())
            .filter(|cell| cell.formula.is_some())
            .count();
        let merge_count = workbook
            .sheets
            .iter()
            .map(|sheet| sheet.merged_ranges.len())
            .sum();
        let mut diagnostics = Self {
            warnings,
            errors: Vec::new(),
            stats: ParseStats {
                sheet_count: Some(workbook.sheets.len()),
                cell_count: Some(cell_count),
                block_count: None,
                formula_count: Some(formula_count),
                merge_count: Some(merge_count),
                chart_count: Some(workbook.sheets.iter().map(|sheet| sheet.charts.len()).sum()),
            },
            capabilities: vec![
                "typedCells".into(),
                "formulas".into(),
                "styles".into(),
                "merges".into(),
                "rowColumnGeometry".into(),
                "sheetViews".into(),
                "charts".into(),
                "dataValidations".into(),
            ],
        };
        if workbook
            .sheets
            .iter()
            .flat_map(|sheet| &sheet.cells)
            .any(|cell| cell.sparkline.is_some())
        {
            diagnostics.capabilities.push("sparklines".into());
        }
        if workbook.sheets.iter().any(|sheet| sheet.outline.is_some()) {
            diagnostics.capabilities.push("sheetOutlines".into());
        }
        if !workbook.pivot_tables.is_empty() {
            diagnostics.capabilities.push("pivotTables".into());
        }
        if !workbook.tables.is_empty() {
            diagnostics.capabilities.push("structuredTables".into());
        }
        if workbook
            .sheets
            .iter()
            .any(|sheet| !sheet.conditional_formats.is_empty())
        {
            diagnostics
                .capabilities
                .push("conditionalFormatting".into());
        }
        if workbook
            .sheets
            .iter()
            .any(|sheet| sheet.auto_filter.is_some())
        {
            diagnostics.capabilities.push("autoFilter".into());
        }
        if workbook
            .sheets
            .iter()
            .flat_map(|sheet| &sheet.charts)
            .any(|chart| chart.pivot_table_id.is_some())
        {
            diagnostics.capabilities.push("pivotCharts".into());
        }
        diagnostics
    }

    pub fn document(document: &StructuredDocument) -> Self {
        let block_count = document.blocks.iter().map(count_blocks).sum();
        Self {
            warnings: document.warnings.clone(),
            errors: Vec::new(),
            stats: ParseStats {
                sheet_count: None,
                cell_count: None,
                block_count: Some(block_count),
                formula_count: None,
                merge_count: None,
                chart_count: None,
            },
            capabilities: vec![
                "paragraphs".into(),
                "inlineRuns".into(),
                "tables".into(),
                "images".into(),
                "sourceReferences".into(),
            ],
        }
    }
}

fn count_blocks(block: &duke_pages::DocumentBlock) -> usize {
    1 + block.children.iter().map(count_blocks).sum::<usize>()
}

#[derive(Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ParseStats {
    pub sheet_count: Option<usize>,
    pub cell_count: Option<usize>,
    pub block_count: Option<usize>,
    pub formula_count: Option<usize>,
    pub merge_count: Option<usize>,
    pub chart_count: Option<usize>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ParseError {
    pub code: ParseErrorCode,
    pub message: String,
    pub details: Option<String>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "SCREAMING_SNAKE_CASE")]
pub enum ParseErrorCode {
    InvalidInput,
    UnsupportedFormat,
    InvalidOfficeFile,
    ParserFailure,
    SerializationFailure,
}

/// The structured diagnostic returned by a failed native parse.
#[derive(Debug)]
#[non_exhaustive]
pub struct ParseFailure {
    pub error: ParseError,
}

impl ParseFailure {
    pub fn new(code: ParseErrorCode, message: impl Into<String>, details: Option<String>) -> Self {
        Self {
            error: ParseError {
                code,
                message: message.into(),
                details,
            },
        }
    }

    pub fn invalid_input(message: impl Into<String>) -> Self {
        Self::new(ParseErrorCode::InvalidInput, message, None)
    }

    pub fn unsupported(message: impl Into<String>) -> Self {
        Self::new(ParseErrorCode::UnsupportedFormat, message, None)
    }

    pub fn office_file(error: impl Into<String>) -> Self {
        Self::new(
            ParseErrorCode::InvalidOfficeFile,
            "Invalid or corrupted office file",
            Some(error.into()),
        )
    }
}

#[derive(Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct WorkbookPayload {
    /// Slicer and timeline projections from related XLSX parts and drawing anchors.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_slicers: Option<crate::native_slicer_source::NativeSlicerSource>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub native_thread_people: Vec<office_io_common::sheet_cell_threads::Person>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub unbound_slicer_sources: Vec<office_io_common::unbound_slicer_sources::Source>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_cell_metadata: Option<office_io_common::native_cell_metadata::CellMetadataCatalog>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_workbook_views: Option<office_io_common::workbook_views::WorkbookViews>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_workbook_revisions: Option<office_io_common::workbook_revisions::WorkbookRevisions>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub external_links: Option<office_io_common::sheet_external_links::ExternalLinks>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_protection: Option<office_io_common::workbook_native_protection::WorkbookProtection>,
    #[serde(skip_serializing_if = "std::collections::BTreeMap::is_empty")]
    pub native_embedding_anchors:
        std::collections::BTreeMap<String, office_io_common::office_embed::EmbeddedAnchor>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub print_settings: Option<Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub watermark: Option<office_io_common::sheet_watermark::Watermark>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub default_font: Option<Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub default_style: Option<Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_workbook_default_style: Option<StylePayload>,
    /// Original XML Spreadsheet workbook; it is never a second editable model.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub spreadsheet_ml_source: Option<String>,
    #[serde(skip_serializing_if = "serde_json::Map::is_empty")]
    pub range_themes: serde_json::Map<String, Value>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub range_theme_order: Vec<String>,
    #[serde(skip_serializing_if = "std::collections::BTreeMap::is_empty")]
    pub native_table_themes:
        std::collections::BTreeMap<String, office_io_common::table_theme::NativeStyleSource>,
    pub sheets: Vec<SheetPayload>,
    pub pivot_tables: Vec<Value>,
    pub tables: Vec<Value>,
    pub date1904: bool,
    pub active_sheet: Option<usize>,
    pub defined_names: Vec<DefinedNamePayload>,
    pub local_defined_names: Vec<LocalDefinedNamePayload>,
    pub properties: WorkbookPropertiesPayload,
    pub structure_protected: bool,
    pub text_truncated: bool,
    /// Native reader validation precedes frontend restoration and helper removal.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub formula_calendar_source:
        Option<office_io_common::sheet_formula_calendar_source::FormulaCalendarSource>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DefinedNamePayload {
    pub name: String,
    pub refers_to: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hidden: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub comment: Option<String>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct LocalDefinedNamePayload {
    pub sheet: String,
    pub name: String,
    pub refers_to: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hidden: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub comment: Option<String>,
}

#[derive(Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct WorkbookPropertiesPayload {
    pub title: Option<String>,
    pub subject: Option<String>,
    pub creator: Option<String>,
    pub keywords: Option<String>,
    pub description: Option<String>,
    pub last_modified_by: Option<String>,
    pub company: Option<String>,
    pub created: Option<String>,
}

#[derive(Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetPayload {
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub legacy_query_tables: Vec<office_io_common::sheet_legacy_query::LegacyQueryTable>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sort_info: Option<office_io_common::sheet_sort_state::WorksheetSort>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub legacy_sort_hint: Option<office_io_common::sheet_sort_state::LegacySortHint>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub cell_notes: Vec<office_io_common::sheet_cell_notes::CellNote>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub cell_threads: Vec<office_io_common::sheet_cell_threads::CellThread>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub native_editable_ranges: Vec<office_io_common::sheet_editable_ranges::EditableRange>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_protection: Option<office_io_common::sheet_native_protection::SheetProtection>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub images: Vec<Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub background_image: Option<Value>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub shapes: Vec<Value>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub native_drawing_anchors: Vec<office_io_common::sheet_shape::native::NativeAnchor>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub drawing_state: Option<Value>,
    pub name: String,
    pub is_worksheet: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub chart_sheet: Option<ChartSheetPayload>,
    pub visible: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tab_color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_tab_color: Option<Value>,
    pub cells: Vec<CellPayload>,
    pub dimensions: Option<DimensionPayload>,
    pub merged_ranges: Vec<RangePayload>,
    pub column_widths: Vec<AxisPayload>,
    pub row_heights: Vec<AxisPayload>,
    pub axis_unit: String,
    pub column_width_spans: Vec<AxisSpanPayload<f64>>,
    pub row_height_spans: Vec<AxisSpanPayload<f64>>,
    pub row_auto_height_spans: Vec<AxisSpanPayload<bool>>,
    pub row_auto_heights: Vec<AxisPayload>,
    pub default_row_auto_height: Option<bool>,
    pub row_count: Option<u32>,
    pub column_count: Option<u32>,
    /// Retain exact imported units and source geometry beside the CSS-pixel projection.
    pub source_axis_dimensions: Value,
    pub default_column_width: Option<f64>,
    pub default_row_height: Option<f64>,
    pub gridlines: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub gridlines_color: Option<String>,
    pub freeze_panes: Option<FreezePanePayload>,
    pub zoom: Option<u16>,
    pub show_headers: Option<bool>,
    pub right_to_left: bool,
    pub hidden_rows: Vec<u32>,
    pub hidden_columns: Vec<u16>,
    pub row_hidden_spans: Vec<AxisSpanPayload<bool>>,
    pub column_hidden_spans: Vec<AxisSpanPayload<bool>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub outline: Option<office_io_common::sheet_outline_source::SheetOutlineState>,
    pub source_outline: Value,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub auto_filter: Option<crate::sheet_filter_import::AutoFilterState>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub source_auto_filter: Option<office_io_common::OfficeFilterNode>,
    pub hyperlinks: Vec<HyperlinkPayload>,
    pub data_validations: Vec<DataValidationPayload>,
    pub conditional_formats: Vec<Value>,
    pub style_fidelity: String,
    pub style_losses: Vec<StyleLossPayload>,
    /// Charts read from the worksheet drawing part. Unsupported chart
    /// constructs remain in the sidecar metadata rather than being dropped.
    pub charts: Vec<ChartPayload>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct ChartSheetPayload {
    /// Native drawing order identifies the primary independently of author IDs.
    pub primary_chart_index: usize,
    pub zoom_to_fit: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_properties: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_protection: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_views: Option<String>,
    pub native_protected: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_extras: Option<Value>,
}

#[derive(Debug, Serialize, serde::Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DataValidationPayload {
    pub id: String,
    #[serde(rename = "type")]
    pub validation_type: String,
    pub ranges: Vec<DataValidationRangePayload>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub formula_anchor: Option<DataValidationFormulaAnchorPayload>,
    pub operator: String,
    pub formula1: String,
    pub formula2: Option<String>,
    pub allow_blank: bool,
    pub show_drop_down: Option<bool>,
    pub show_error_message: bool,
    pub error_style: Option<String>,
    pub error_title: Option<String>,
    pub error: Option<String>,
    pub show_input_message: bool,
    pub prompt_title: Option<String>,
    pub prompt: Option<String>,
    #[serde(flatten)]
    pub extensions: serde_json::Map<String, Value>,
}

#[derive(Debug, Serialize, serde::Deserialize)]
pub struct DataValidationFormulaAnchorPayload {
    pub row: u32,
    pub col: u32,
}

#[derive(Debug, Serialize, serde::Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DataValidationRangePayload {
    pub start_row: u32,
    pub start_col: u32,
    pub end_row: u32,
    pub end_col: u32,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartPayload {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub office_chart_source: Option<Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub drawing_geometry: Option<Value>,
    pub index: usize,
    pub kind: String,
    pub title: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub subtitle: Option<String>,
    pub series: Vec<ChartSeriesPayload>,
    pub legend: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub legend_position: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub legend_font: Option<office_io_common::chart_options::Font>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub options: Option<office_io_common::chart_options::Options>,
    /// Exact authored source is accepted only while native settings/references match.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub authored: Option<Value>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub unsupported_reasons: Vec<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub office_source: Option<String>,
    pub data_labels: bool,
    pub x_axis_title: Option<String>,
    pub y_axis_title: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub x_axis: Option<ChartAxisPayload>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub y_axis: Option<ChartAxisPayload>,
    pub from: AnchorCellPayload,
    pub to: AnchorCellPayload,
    pub drawing: Option<ChartDrawingPayload>,
    pub pivot_table_id: Option<String>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartSeriesPayload {
    pub name: Option<String>,
    pub categories: Option<String>,
    pub values: String,
    pub bubble_sizes: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_kind: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub options: Option<office_io_common::chart_options::Series>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub trendlines: Vec<office_io_common::chart_options::Trendline>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub error_bars: Vec<ChartErrorBarPayload>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartErrorBarPayload {
    #[serde(flatten)]
    pub options: office_io_common::chart_options::ErrorBar,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub plus_formula: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub minus_formula: Option<String>,
}

pub type ChartAxisPayload = office_io_common::chart_options::Axis;

#[derive(Debug, Default, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct AnchorCellPayload {
    pub row: u32,
    pub col: u16,
}

#[derive(Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartDrawingPayload {
    pub object_index: usize,
    pub from_cell: Option<AnchorCellPayload>,
    pub to_cell: Option<AnchorCellPayload>,
    pub from_offset_emu: Option<[i64; 2]>,
    pub to_offset_emu: Option<[i64; 2]>,
    pub absolute_size_emu: Option<[u64; 2]>,
    pub crop: Option<[u32; 4]>,
    pub rotation_mdeg: Option<i32>,
    pub z_order: Option<i32>,
    pub alt_text: Option<String>,
    pub name: Option<String>,
    pub behavior: String,
    pub chart_palette: Vec<String>,
    pub chart_default_latin_font_family: Option<String>,
    pub chart_category_axis_visible: Option<bool>,
    pub chart_category_axis_shifted: Option<bool>,
    pub chart_value_axis_visible: Option<bool>,
    pub chart_category_major_gridlines: Option<bool>,
    pub chart_value_major_gridlines: Option<bool>,
    pub chart_bar_direction: String,
    pub chart_frame_fill: String,
    pub chart_frame_style_losses: Vec<String>,
    pub chart_unsupported_reasons: Vec<String>,
    pub chart_series_caches: Vec<ChartSeriesCachePayload>,
    pub chart_series_styles: Vec<ChartSeriesStylePayload>,
    /// Text styles use a stable JSON shape because rxls intentionally keeps
    /// this sidecar non-exhaustive for renderer-specific consumers.
    pub chart_text_styles: Value,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartSeriesCachePayload {
    pub name: Vec<ChartCachedPointPayload>,
    pub categories: Vec<ChartCachedPointPayload>,
    pub values: Vec<ChartCachedPointPayload>,
    pub bubble_sizes: Vec<ChartCachedPointPayload>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartCachedPointPayload {
    pub index: u32,
    pub value: String,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartSeriesStylePayload {
    pub marker: String,
    pub marker_size: Option<u8>,
    pub line_visible: bool,
    pub line_color: Option<String>,
    pub line_width_emu: Option<u32>,
    pub losses: Vec<String>,
}

#[derive(Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CellPayload {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub image: Option<Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub metadata: Option<Value>,
    pub row: u32,
    pub col: u16,
    pub value: Value,
    pub data_type: String,
    pub cached_data_type: Option<String>,
    pub display: String,
    pub formula: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_formula: Option<NativeCellFormulaPayload>,
    pub style: Option<StylePayload>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub direct_style_properties: Option<Vec<String>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub authored_style: Option<Value>,
    pub rich_text: Vec<RichTextRunPayload>,
    pub hyperlink: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hyperlink_tooltip: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sparkline: Option<SparklinePayload>,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct NativeCellFormulaPayload {
    #[serde(rename = "type")]
    pub formula_type: String,
    pub reference: String,
    pub formula: String,
    pub attributes: std::collections::BTreeMap<String, String>,
    /// A cell metadata record can carry dynamic-array semantics; it is not a fixed CSE proof.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cell_metadata_index: Option<u32>,
    /// Only present for a confirmed XLDAPR metadata record.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub dynamic_array: Option<office_io_common::dynamic_array_metadata::DynamicArrayProperties>,
}

pub use office_io_common::sparkline_io::SparklineSpec as SparklinePayload;

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct StylePayload {
    pub font: Option<FontPayload>,
    pub fill: Option<String>,
    pub number_format: Option<String>,
    pub horizontal: Option<String>,
    pub vertical: Option<String>,
    pub wrap: bool,
    pub rotation: i16,
    pub rotation_vertical: bool,
    pub indent: u8,
    pub shrink_to_fit: bool,
    pub fill_pattern: Option<String>,
    pub fill_background: Option<String>,
    pub fill_foreground: Option<String>,
    pub border: Option<BorderPayload>,
    pub protection: Option<ProtectionPayload>,
}

#[derive(Debug, Clone, Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FontPayload {
    pub name: Option<String>,
    pub size_pt: Option<u16>,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub strikethrough: bool,
    pub color: Option<String>,
    pub script: Option<String>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RichTextRunPayload {
    pub text: String,
    pub font: FontPayload,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hyperlink: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hyperlink_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hyperlink_tooltip: Option<String>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct BorderPayload {
    pub left: String,
    pub right: String,
    pub top: String,
    pub bottom: String,
    pub color: Option<String>,
    pub left_color: Option<String>,
    pub right_color: Option<String>,
    pub top_color: Option<String>,
    pub bottom_color: Option<String>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FreezePanePayload {
    pub rows: u32,
    pub columns: u16,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub first_row: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub first_column: Option<u16>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ProtectionPayload {
    pub locked: Option<bool>,
    pub hidden: bool,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct HyperlinkPayload {
    pub row: u32,
    pub col: u16,
    pub target: String,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct StyleLossPayload {
    pub kind: String,
    pub occurrences: u32,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DimensionPayload {
    pub first_row: u32,
    pub first_col: u16,
    pub last_row: u32,
    pub last_col: u16,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RangePayload {
    pub first_row: u32,
    pub first_col: u16,
    pub last_row: u32,
    pub last_col: u16,
}

#[derive(Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct AxisPayload {
    pub index: u32,
    pub size: f64,
}

#[derive(Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct AxisSpanPayload<T> {
    pub start: u32,
    pub end: u32,
    pub value: T,
}

#[cfg(test)]
mod tests {
    use super::{DocumentModel, WorkbookPayload, WorkbookPropertiesPayload};

    #[test]
    fn spreadsheet_payload_uses_tagged_model_type_and_data() {
        let payload = DocumentModel::Spreadsheet(WorkbookPayload {
            native_slicers: None,
            native_thread_people: Vec::new(),
            unbound_slicer_sources: Vec::new(),
            native_cell_metadata: None,
            native_workbook_views: None,
            native_workbook_revisions: None,
            external_links: None,
            native_protection: None,
            native_embedding_anchors: std::collections::BTreeMap::new(),
            print_settings: None,
            watermark: None,
            default_font: None,
            default_style: None,
            native_workbook_default_style: None,
            spreadsheet_ml_source: None,
            range_themes: serde_json::Map::new(),
            range_theme_order: Vec::new(),
            native_table_themes: std::collections::BTreeMap::new(),
            formula_calendar_source: None,
            sheets: Vec::new(),
            pivot_tables: Vec::new(),
            tables: Vec::new(),
            date1904: false,
            active_sheet: None,
            defined_names: Vec::new(),
            local_defined_names: Vec::new(),
            properties: WorkbookPropertiesPayload {
                title: None,
                subject: None,
                creator: None,
                keywords: None,
                description: None,
                last_modified_by: None,
                company: None,
                created: None,
            },
            structure_protected: false,
            text_truncated: false,
        });

        let json = serde_json::to_value(payload).expect("model must serialize");
        assert_eq!(json["modelType"], "spreadsheet");
        assert!(json["data"].is_object());
        assert_eq!(json["data"]["date1904"], false);
    }
}
