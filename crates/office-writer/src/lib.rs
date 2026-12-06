mod docx;
mod delimited;
mod drawing_group_ink;
mod error;
mod embedded_office_package;
mod embedded_ole_workbook;
mod opc;
pub mod package_signature;
pub mod pdf;
#[cfg(target_arch = "wasm32")]
mod pdf_wasm;
#[cfg(target_arch = "wasm32")]
mod wasm_api;
#[cfg(target_arch = "wasm32")]
mod signature_wasm;
#[cfg(target_arch = "wasm32")]
mod signature_private_key_wasm;
#[cfg(target_arch = "wasm32")]
mod signature_pkcs12_wasm;
#[cfg(target_arch = "wasm32")]
mod signature_secret_input;
#[cfg(target_arch = "wasm32")]
mod signature_evidence_wasm;
mod xlsx;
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
mod smart_art_package;
mod xlsx_smart_art;
