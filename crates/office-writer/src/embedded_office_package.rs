//! Materialize a confirmed embedded author through the same native Office writers.

use serde_json::Value;

use crate::opc::Package;
use crate::{ExportError, export_docx_bytes, export_xlsx_bytes};

pub(crate) const PACKAGE_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package";

pub(crate) fn write(package: &mut Package, directory: &str, index: usize, model: &Value)
    -> Result<(String, &'static str), ExportError>
{
    let data = serde_json::to_string(model).map_err(|error| ExportError::invalid(error.to_string()))?;
    let (extension, mime, program, bytes) = match model.get("kind").and_then(Value::as_str) {
        Some("workbook") => ("xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "Excel.Sheet.12", export_xlsx_bytes(&data)?.0),
        Some("document") => ("docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            "Word.Document.12", export_docx_bytes(&data)?.0),
        _ => return Err(ExportError::invalid("Embedded source has no Office document kind.")),
    };
    let path = format!("{directory}/embeddings/officeEmbedded{index}.{extension}");
    package.add_binary(&path, mime, bytes)?;
    Ok((path, program))
}
