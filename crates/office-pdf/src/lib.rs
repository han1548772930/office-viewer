//! Native PDF operations with a stable public API and feature-scoped implementation modules.

mod annotations;
mod content;
mod document;
mod export;
mod forms;
mod navigation;
#[cfg(target_arch = "wasm32")]
mod platform;
mod rendering;
mod security;

pub use annotations::mentions::PdfAnnotationMention;
pub use annotations::annotation::{
    PdfAnnotationFrame, PdfAnnotationKind, PdfAnnotationPaint, PdfAnnotationReviewState, PdfAnnotationSpec, PdfNativeAnnotation,
};
pub use content::chart::{PdfChartKind, PdfChartSeries, PdfChartSpec};
pub use content::content_image_extract::PdfContentImageData;
pub use content::content_images::{
    PdfContentImageAssetSpec, PdfContentImageFormat, PdfContentImageInfo, PdfContentImageSpec,
    PdfImageSourceType, PdfVisualSignatureMethod, inspect_content_image,
};
pub use content::content_objects::{
    PdfContentAlignment, PdfContentDirection, PdfContentObjectKind, PdfContentObjectSpec,
    PdfNativeContentObject, read_authored_pdf_image,
};
pub use content::divider::{PdfDividerLineCap, PdfDividerLineJoin, PdfDividerStrokeStyle};
pub use content::ocr::{PdfOcrPage, PdfOcrSpan, apply_pdf_ocr};
pub use content::search::{
    PdfSearch, PdfSearchMatch, PdfSearchOutcome, PdfSearchPage, PdfSearchRectangle,
};
pub use content::structured_content::{
    PdfBlockTextStyle, PdfListKind, PdfListPreset, PdfParagraphBlock, PdfParagraphLineHeightMode,
    PdfParagraphStyle, PdfStructuredContent, PdfTableCell, PdfTableCellBorders,
    PdfTableCellPadding, PdfTableCellStroke, PdfTableRange, PdfTableTheme, PdfTableThemeId,
    PdfTableThemeOptions, PdfTableThemeSnapshot, PdfTableVerticalAlign, PdfTextListStyle,
    PdfTextRun,
};
pub use content::structured_layout::{
    PdfContentAutoFitLayout, PdfContentAutoFitRequest, PdfContentMarkerLayout,
    PdfContentRecordLayout, PdfContentTextCaretLayout, PdfContentTextGlyphLayout,
    PdfContentTextRunLayout, layout_content_auto_fit, layout_content_records,
};
pub use content::text_edit::PdfTextEdit;
pub use content::text_layer::{PdfTextGlyph, PdfTextSpan, read_pdf_text};
pub use content::text_style::{PdfTextAutoFit, PdfTextBaseline};
pub use content::word_art::{
    PdfWordArtGlow, PdfWordArtGradient, PdfWordArtOutline, PdfWordArtPreset, PdfWordArtShadow,
    PdfWordArtStyle,
};
pub use document::document_info::{
    PdfDocumentInfo, PdfInspection, inspect_pdf_document, inspect_pdf_document_with_password,
};
pub use document::merge::{PdfMergeResult, merge_pdf};
pub use document::page_boxes::{PdfPageFrameEdit, edit_pdf_page_frame};
pub use document::page_copy::copy_pdf_page;
pub use document::page_tree::{PdfError, PdfPageGeometry, PdfPageSpec, inspect_pdf, write_pdf};
pub use export::docx::{PdfDocxExtract, PdfDocxModel};
pub use export::download::{
    PdfImageArchive, PdfImageDownloadFormat, PdfImageDownloadOptions, PdfImageDownloadPage,
    PdfTextDownload, download_pdf_image, download_pdf_images_zip, download_pdf_text,
};
pub use export::pdfa::{PdfArchiveDownload, PdfArchiveTags};
pub use export::rtf::{PdfRtfDownload, download_pdf_rtf};
pub use forms::form::{
    PdfFormChoice, PdfFormTabOrder, PdfFormValue, PdfFormValueSpec, PdfFormWidgetKind,
    PdfNativeFormField,
};
pub use forms::form_action::{
    PdfFormActionProblem, PdfNativeFormAction, PdfNativeFormSubmission, PdfNativeSubmissionField,
    PdfSubmissionButtonExport, PdfSubmissionSelector,
};
pub use forms::form_design::{
    PdfFormDesignChoiceSpec, PdfFormDesignFieldSpec, PdfFormDesignKind, PdfFormDesignPlan,
    PdfFormDesignWidgetSpec, edit_pdf_form_design,
};
pub use navigation::destination::PdfDestination;
pub use navigation::link_write::{PdfLinkSpec, PdfLinkTargetSpec};
pub use navigation::links::{PdfLinkTarget, PdfNativeLink};
pub use navigation::outline::{PdfOutlineItem, edit_pdf_outline};
pub use navigation::outline_edit::{PdfOutlineEdit, PdfOutlineTarget};
pub use rendering::render::{PdfRaster, render_pdf_page};
pub use security::protection::{PdfFilePermissions, PdfPermissionSettings, protect_pdf};
pub use security::redaction::{PdfRedactionPage, PdfRedactionRect, redact_pdf};
pub use security::sanitize::{
    PdfMetadataPatch, PdfSanitizeOptions, edit_pdf_metadata, sanitize_pdf,
};
pub use security::signatures::{
    PdfSignatureByteSpan, PdfSignatureInspection, PdfSignatureProof, PdfSignatureRecord,
    PdfSignatureStatus, inspect_pdf_signature_paths, inspect_pdf_signatures,
};
