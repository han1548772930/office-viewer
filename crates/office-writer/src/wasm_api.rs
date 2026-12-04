use crate::{
    docx,
    error::{ExportError, ExportWarning},
    opc::Package,
    xlsx,
};
use office_wasm_bridge::{
    self as bridge, BoundaryCopyStats, CONTROL_VERSION, TaskControl, TaskKind,
};
use serde::{Deserialize, Serialize};
use wasm_bindgen::prelude::*;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct WriteOptions {
    format: String,
    #[serde(default)]
    sheet_id: Option<String>,
}

fn run(
    kind: &str,
    data: &str,
    options: &WriteOptions,
) -> Result<(Vec<u8>, Vec<ExportWarning>), ExportError> {
    if kind == "workbook" && options.format == "csv" {
        return crate::export_csv_bytes(data, options.sheet_id.as_deref());
    }
    if kind == "workbook" && options.format == "tsv" {
        return crate::export_tsv_bytes(data, options.sheet_id.as_deref());
    }
    if !matches!(
        (kind, options.format.as_str()),
        ("workbook", "xlsx") | ("document", "docx")
    ) {
        return Err(ExportError::unsupported(
            "Export format does not match the Office model",
        ));
    }
    let mut package = Package::new();
    let warnings = match kind {
        "workbook" => xlsx::write(data, &mut package)?,
        "document" => docx::write(data, &mut package)?,
        other => {
            return Err(ExportError::unsupported(format!(
                "unsupported export kind: {other}"
            )));
        }
    };
    Ok((package.finish()?, warnings))
}

fn js_error(error: ExportError) -> JsValue {
    #[derive(Serialize)]
    struct Failure {
        ok: bool,
        error: ExportError,
    }
    bridge::to_control(&Failure { ok: false, error }).unwrap_or_else(|error| error)
}

#[wasm_bindgen]
pub struct ExportResult {
    bytes: Vec<u8>,
    warnings: Vec<ExportWarning>,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}

impl ExportResult {
    pub(crate) fn from_parts(
        bytes: Vec<u8>,
        warnings: Vec<ExportWarning>,
        context: TaskControl,
        transfer: BoundaryCopyStats,
    ) -> Self {
        Self {
            bytes,
            warnings,
            context,
            transfer,
        }
    }
}

#[wasm_bindgen]
impl ExportResult {
    /// Safe default: one copy of the valid result region into an independent
    /// transferable buffer. The retained Rust Vec is never cloned or transferred.
    pub fn copy_bytes(&mut self) -> Result<js_sys::Uint8Array, JsValue> {
        self.context
            .budget
            .check_output(self.bytes.len())
            .map_err(bridge::error_to_js)?;
        self.context
            .budget
            .check_working(self.bytes.capacity().saturating_add(self.bytes.len()))
            .map_err(bridge::error_to_js)?;
        bridge::copy_bytes_out(&self.bytes, &mut self.transfer)
    }

    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'a> {
            context: &'a TaskControl,
            byte_length: usize,
            warnings: &'a [ExportWarning],
            transfer: &'a BoundaryCopyStats,
        }
        self.transfer.control_dto_conversions += 1;
        bridge::to_control(&Metadata {
            context: &self.context,
            byte_length: self.bytes.len(),
            warnings: &self.warnings,
            transfer: &self.transfer,
        })
    }
}

#[wasm_bindgen]
pub fn writer_protocol_version() -> u32 {
    CONTROL_VERSION
}

#[wasm_bindgen]
pub fn writer_formats() -> Result<JsValue, JsValue> {
    bridge::to_control(&["xlsx", "csv", "tsv", "docx", "pdf"])
}

/// Import a UTF-8 snapshot only after validating control and allocation budgets.
/// The JS buffer remains caller-owned; one fallible copy enters retained WASM
/// storage. JSON borrows that storage and never creates a second Rust String.
#[wasm_bindgen]
pub async fn write_office_utf8(
    kind: String,
    input: js_sys::Uint8Array,
    control: JsValue,
    options: JsValue,
) -> Result<ExportResult, JsValue> {
    let context: TaskControl = bridge::from_control(control)?;
    let options: WriteOptions = bridge::from_control(options)?;
    context
        .validate(TaskKind::Export)
        .map_err(bridge::error_to_js)?;
    context
        .budget
        .check_input(input.length() as usize)
        .map_err(bridge::error_to_js)?;
    context
        .budget
        .check_working((input.length() as usize).saturating_mul(2))
        .map_err(bridge::error_to_js)?;
    bridge::yield_to_browser().await?;
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 2,
        // UTF-8 encoding on the JS side is separately reported by its Worker.
        json_conversions: 1,
        ..Default::default()
    };
    // Recheck the actual view after yielding: resizable input can grow/shrink
    // and callers can transfer its buffer while the Promise is pending.
    let input_limit = context
        .budget
        .max_input_bytes
        .min(context.budget.max_working_bytes / 2);
    let data = bridge::copy_bytes_in(&input, input_limit, &mut transfer)?;
    let snapshot = std::str::from_utf8(&data).map_err(|error| {
        js_error(ExportError::invalid(format!(
            "Office snapshot is not valid UTF-8: {error}"
        )))
    })?;
    let (bytes, warnings) = run(&kind, snapshot, &options).map_err(js_error)?;
    context
        .budget
        .check_output(bytes.len())
        .map_err(bridge::error_to_js)?;
    context
        .budget
        .check_working(
            bytes
                .capacity()
                .saturating_add(data.len().saturating_mul(2)),
        )
        .map_err(bridge::error_to_js)?;
    Ok(ExportResult {
        bytes,
        warnings,
        context,
        transfer,
    })
}

#[cfg(test)]
#[path = "wasm_api_tests.rs"]
mod tests;
