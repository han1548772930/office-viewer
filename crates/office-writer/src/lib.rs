mod docx;
mod error;
mod embedded_office_package;
mod opc;
#[cfg(target_arch = "wasm32")]
mod wasm_api;
mod xlsx;
pub(crate) mod xml;

pub use error::{ExportError, ExportWarning};
#[cfg(target_arch = "wasm32")]
pub use wasm_api::write_office;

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
mod smart_art_package;
mod xlsx_smart_art;
