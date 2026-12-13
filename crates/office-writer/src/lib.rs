mod docx;
#[path = "package/delimited.rs"]
mod delimited;
#[path = "drawing/drawing_group_ink.rs"]
mod drawing_group_ink;
#[path = "package/error.rs"]
mod error;
#[path = "embedding/embedded_office_package.rs"]
mod embedded_office_package;
#[path = "embedding/embedded_ole_workbook.rs"]
mod embedded_ole_workbook;
#[cfg(any(target_arch = "wasm32", test))]
#[path = "embedding/ole_preview.rs"]
mod ole_preview;
#[path = "package/opc.rs"]
mod opc;
#[path = "signature/package_signature.rs"]
pub mod package_signature;
pub mod pdf;
#[cfg(target_arch = "wasm32")]
#[path = "pdf/pdf_wasm.rs"]
mod pdf_wasm;
#[cfg(target_arch = "wasm32")]
#[path = "wasm/wasm_api.rs"]
mod wasm_api;
#[cfg(target_arch = "wasm32")]
#[path = "signature/signature_wasm.rs"]
mod signature_wasm;
#[cfg(target_arch = "wasm32")]
#[path = "signature/signature_private_key_wasm.rs"]
mod signature_private_key_wasm;
#[cfg(target_arch = "wasm32")]
#[path = "signature/signature_pkcs12_wasm.rs"]
mod signature_pkcs12_wasm;
#[cfg(target_arch = "wasm32")]
#[path = "signature/signature_secret_input.rs"]
mod signature_secret_input;
#[cfg(target_arch = "wasm32")]
#[path = "signature/signature_evidence_wasm.rs"]
mod signature_evidence_wasm;
mod xlsx;
#[path = "package/xml.rs"]
pub(crate) mod xml;

pub use error::{ExportError, ExportWarning};
#[cfg(target_arch = "wasm32")]
pub use wasm_api::write_office_utf8;

/// Export a workbook model to a native XLSX package and return export diagnostics.
pub fn export_xlsx_bytes(data: &str) -> Result<(Vec<u8>, Vec<ExportWarning>), ExportError> {
    let mut package = opc::Package::new();
    let warnings = xlsx::write(data, &mut package)?;
    Ok((package.finish()?, warnings))
}

/// Export a document model to a native DOCX package and return export diagnostics.
pub fn export_docx_bytes(data: &str) -> Result<(Vec<u8>, Vec<ExportWarning>), ExportError> {
    let mut package = opc::Package::new();
    let warnings = docx::write(data, &mut package)?;
    Ok((package.finish()?, warnings))
}

pub fn export_csv_bytes(data: &str, sheet_id: Option<&str>) -> Result<(Vec<u8>, Vec<ExportWarning>), ExportError> {
    delimited::write(data, ',', sheet_id)
}
pub fn export_tsv_bytes(data: &str, sheet_id: Option<&str>) -> Result<(Vec<u8>, Vec<ExportWarning>), ExportError> {
    delimited::write(data, '\t', sheet_id)
}
#[path = "drawing/smart_art_package.rs"]
mod smart_art_package;
#[path = "xlsx/drawing/xlsx_smart_art.rs"]
mod xlsx_smart_art;
