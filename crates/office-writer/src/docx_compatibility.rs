//! Write the same authored compatibility metadata consumed by document layout.

use crate::ExportError;
use office_io_common::document_compatibility::{self, DocumentCompatibility};
use serde_json::Value;

pub(super) fn settings(model: &Value) -> Result<String, ExportError> {
    let Some(value) = model
        .get("metadata")
        .and_then(|metadata| metadata.get("documentCompatibility"))
    else {
        // Keep the existing mode-12 defaults for new/older internal snapshots.
        return Ok(String::new());
    };
    let compatibility: DocumentCompatibility = serde_json::from_value(value.clone())
        .map_err(|error| ExportError::invalid(format!("DOCX_COMPATIBILITY_INVALID: {error}")))?;
    document_compatibility::to_xml(&compatibility).map_err(ExportError::invalid)
}
