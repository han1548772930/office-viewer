//! Materialize a confirmed embedded author through the same native Office writers.

use serde_json::Value;

use crate::opc::Package;
use crate::{ExportError, export_docx_bytes, export_xlsx_bytes};

pub(crate) const PACKAGE_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package";

pub(crate) fn write(
    package: &mut Package,
    directory: &str,
    index: usize,
    model: &Value,
) -> Result<(String, &'static str), ExportError> {
    // A snapshot is a finite author tree. Reuse the native writer at every
    // level while bounding recursion and expansion before creating any part.
    let mut pending = vec![(model, 0usize)];
    let mut nodes = 0usize;
    while let Some((value, depth)) = pending.pop() {
        nodes += 1;
        if nodes > 2_000_000 {
            return Err(ExportError::invalid("Embedded Office source exceeds its node budget."));
        }
        match value {
            Value::Array(values) => pending.extend(values.iter().map(|value| (value, depth))),
            Value::Object(fields) => {
                let next_depth = depth + usize::from(fields.contains_key("snapshot") && fields.contains_key("embeddingId"));
                if next_depth > 8 {
                    return Err(ExportError::invalid(
                        "Embedded Office nesting exceeds eight snapshot levels.",
                    ));
                }
                pending.extend(fields.values().map(|value| (value, next_depth)));
            }
            _ => {}
        }
    }
    let data =
        serde_json::to_string(model).map_err(|error| ExportError::invalid(error.to_string()))?;
    if data.len() > office_io_common::office_embed::SNAPSHOT_BYTES {
        return Err(ExportError::invalid("Embedded Office source exceeds 16 MiB."));
    }
    let (extension, mime, program, bytes) = match model.get("kind").and_then(Value::as_str) {
        Some("workbook") => (
            "xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "Excel.Sheet.12",
            export_xlsx_bytes(&data)?.0,
        ),
        Some("document") => (
            "docx",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            "Word.Document.12",
            export_docx_bytes(&data)?.0,
        ),
        _ => {
            return Err(ExportError::invalid(
                "Embedded source has no Office document kind.",
            ));
        }
    };
    let path = format!("{directory}/embeddings/officeEmbedded{index}.{extension}");
    package.add_binary(&path, mime, bytes)?;
    Ok((path, program))
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn deeply_nested_snapshot_is_rejected_before_creating_a_package_part() {
        let mut model = json!({"kind":"document","id":"leaf","blocks":[]});
        for level in 0..9 {
            model = json!({"kind":"document","id":format!("document-{level}"),"blocks":[{
                "id":"embedded","type":"paragraph","metadata":{"officeEmbeddedDocBlock":{
                    "embeddingId":format!("embed-{level}"),"childId":model["id"],"snapshot":{"revision":0,"model":model}
                }}
            }]});
        }
        let mut package = Package::new();
        let error = write(&mut package, "word", 1, &model).expect_err("unbounded nested native writers are refused");
        assert!(error.to_string().contains("eight snapshot levels"));
        assert!(!package.contains_part("word/embeddings/officeEmbedded1.docx"));
    }
}
