use crate::model::{ParseEnvelope, ParseFailure};
use crate::parser::{parse_document_bytes, parse_excel_bytes, parse_office_bytes};
use office_wasm_bridge::{
    BoundaryCopyStats, CONTROL_VERSION, TaskControl, TaskKind, copy_bytes_in, error_to_js,
    from_control, reject_linear_memory_input, to_control, yield_to_browser,
};
use serde::Serialize;
use wasm_bindgen::prelude::*;

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct ParseResult {
    context: TaskControl,
    envelope: ParseEnvelope,
    transfer: BoundaryCopyStats,
}

fn to_js_error(error: ParseFailure) -> JsValue {
    #[derive(Serialize)]
    struct Failure {
        ok: bool,
        error: crate::model::ParseError,
    }
    to_control(&Failure {
        ok: false,
        error: error.error,
    })
    .unwrap_or_else(|error| error)
}

type Parser = fn(&[u8], &str) -> Result<ParseEnvelope, ParseFailure>;

async fn parse(
    bytes: js_sys::Uint8Array,
    file_name: String,
    control: JsValue,
    parser: Parser,
    xml_data: bool,
) -> Result<JsValue, JsValue> {
    reject_linear_memory_input(&bytes.buffer())?;
    let context: TaskControl = from_control(control)?;
    context.validate(TaskKind::Parse).map_err(error_to_js)?;
    context
        .budget
        .check_input(bytes.length() as usize)
        .map_err(error_to_js)?;
    context
        .budget
        .check_working(bytes.length() as usize)
        .map_err(error_to_js)?;
    // This is a real browser/Worker macro task. The parser itself is synchronous:
    // its Worker is terminated on cancel/timeout, never reported as interruptible.
    yield_to_browser().await?;
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    // A caller-owned resizable buffer can grow while the macro task yields.
    // Enforce both limits again at the actual allocation/copy boundary.
    let maximum = context
        .budget
        .max_input_bytes
        .min(context.budget.max_working_bytes);
    let input = copy_bytes_in(&bytes, maximum, &mut transfer)?;
    let envelope = if xml_data && crate::parser::detect_format(&file_name, &input) == "xml" {
        crate::xml_data::parse_with_budget(
            &input,
            &file_name,
            context.budget.max_working_bytes as usize,
            context.budget.max_output_bytes as usize,
        )
    } else {
        parser(&input, &file_name)
    }
    .map_err(to_js_error)?;
    drop(input);
    transfer.control_dto_conversions += 1;
    to_control(&ParseResult {
        context,
        envelope,
        transfer,
    })
}

#[wasm_bindgen]
pub fn parser_protocol_version() -> u32 {
    CONTROL_VERSION
}

#[wasm_bindgen]
pub async fn parse_office(
    bytes: js_sys::Uint8Array,
    file_name: String,
    control: JsValue,
) -> Result<JsValue, JsValue> {
    parse(bytes, file_name, control, parse_office_bytes, true).await
}

#[wasm_bindgen]
pub async fn parse_excel(
    bytes: js_sys::Uint8Array,
    file_name: String,
    control: JsValue,
) -> Result<JsValue, JsValue> {
    parse(bytes, file_name, control, parse_excel_bytes, true).await
}

#[wasm_bindgen]
pub async fn parse_document(
    bytes: js_sys::Uint8Array,
    file_name: String,
    control: JsValue,
) -> Result<JsValue, JsValue> {
    parse(bytes, file_name, control, parse_document_bytes, false).await
}

#[wasm_bindgen]
pub async fn normalize_document_snapshot(
    bytes: js_sys::Uint8Array,
    control: JsValue,
) -> Result<JsValue, JsValue> {
    reject_linear_memory_input(&bytes.buffer())?;
    let context: TaskControl = from_control(control)?;
    context.validate(TaskKind::Parse).map_err(error_to_js)?;
    context
        .budget
        .check_input(bytes.length() as usize)
        .map_err(error_to_js)?;
    context
        .budget
        .check_working(bytes.length() as usize)
        .map_err(error_to_js)?;
    yield_to_browser().await?;
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        json_conversions: 1,
        ..Default::default()
    };
    let maximum = context
        .budget
        .max_input_bytes
        .min(context.budget.max_working_bytes);
    let input = copy_bytes_in(&bytes, maximum, &mut transfer)?;
    let result =
        crate::document_snapshot::normalize_document_snapshot_bytes(&input).map_err(|message| {
            error_to_js(office_wasm_bridge::BridgeError::new(
                "DOCUMENT_SNAPSHOT_INVALID",
                message,
            ))
        })?;
    drop(input);
    #[derive(Serialize)]
    #[serde(rename_all = "camelCase")]
    struct SnapshotResult {
        context: TaskControl,
        normalization: crate::document_snapshot::DocumentSnapshotNormalization,
        transfer: BoundaryCopyStats,
    }
    transfer.control_dto_conversions += 1;
    to_control(&SnapshotResult {
        context,
        normalization: result,
        transfer,
    })
}

#[cfg(test)]
#[path = "wasm_api_tests.rs"]
mod tests;
