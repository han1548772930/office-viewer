mod annotation;
mod content_images;
mod content_objects;
mod document_info;
mod docx;
mod download;
mod form;
mod form_design;
mod link_write;
mod links;
mod merge;
mod ocr;
mod outline;
mod outline_edit;
mod page_boxes;
mod page_tree;
mod pdfa;
mod protection;
mod redaction;
mod render;
mod rtf;
mod sanitize;
mod search;
mod text_edit;
mod text_layer;
#[cfg(target_arch = "wasm32")]
mod wasm;

pub use annotation::{PdfAnnotationKind, PdfAnnotationSpec, PdfNativeAnnotation};
pub use content_images::{
    PdfContentImageAssetSpec, PdfContentImageFormat, PdfContentImageInfo, PdfContentImageSpec,
    PdfVisualSignatureMethod,
    inspect_content_image,
};
pub use content_objects::{
    PdfContentAlignment, PdfContentDirection, PdfContentObjectKind, PdfContentObjectSpec,
    PdfNativeContentObject,
};
pub use document_info::{
    PdfDocumentInfo, PdfInspection, inspect_pdf_document, inspect_pdf_document_with_password,
};
pub use docx::{PdfDocxExtract, PdfDocxModel};
pub use download::{
    PdfImageArchive, PdfImageDownloadFormat, PdfImageDownloadOptions, PdfImageDownloadPage,
    PdfTextDownload, download_pdf_image, download_pdf_images_zip, download_pdf_text,
};
pub use form::{
    PdfFormChoice, PdfFormValue, PdfFormValueSpec, PdfFormWidgetKind, PdfNativeFormField,
};
pub use form_design::{
    PdfFormDesignChoiceSpec, PdfFormDesignFieldSpec, PdfFormDesignKind, PdfFormDesignPlan,
    PdfFormDesignWidgetSpec, edit_pdf_form_design,
};
pub use link_write::{PdfLinkSpec, PdfLinkTargetSpec};
pub use links::{PdfLinkTarget, PdfNativeLink};
pub use merge::{PdfMergeResult, merge_pdf};
pub use ocr::{PdfOcrPage, PdfOcrSpan, apply_pdf_ocr};
pub use outline::{PdfOutlineItem, edit_pdf_outline};
pub use outline_edit::{PdfOutlineEdit, PdfOutlineTarget};
pub use page_boxes::{PdfPageFrameEdit, edit_pdf_page_frame};
pub use page_tree::{PdfError, PdfPageGeometry, PdfPageSpec, inspect_pdf, write_pdf};
pub use pdfa::PdfArchiveDownload;
pub use protection::{PdfFilePermissions, PdfPermissionSettings, protect_pdf};
pub use redaction::{PdfRedactionPage, PdfRedactionRect, redact_pdf};
pub use render::{PdfRaster, render_pdf_page};
pub use rtf::{PdfRtfDownload, download_pdf_rtf};
pub use sanitize::{PdfMetadataPatch, PdfSanitizeOptions, edit_pdf_metadata, sanitize_pdf};
pub use search::{PdfSearch, PdfSearchMatch, PdfSearchOutcome, PdfSearchPage, PdfSearchRectangle};
pub use text_edit::PdfTextEdit;
pub use text_layer::{PdfTextGlyph, PdfTextSpan, read_pdf_text};
