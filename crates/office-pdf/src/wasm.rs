use js_sys::{Reflect, Uint8Array};
use office_wasm_bridge::{self as bridge, BoundaryCopyStats, BridgeError, TaskControl, TaskKind};
use serde::Serialize;
use wasm_bindgen::JsValue;
use wasm_bindgen::prelude::wasm_bindgen;

use crate::page_tree::{self, PdfError, PdfPageGeometry, PdfPageSpec};

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct NativeResult<'a> {
    context: &'a TaskControl,
    pages: Option<&'a [PdfPageGeometry]>,
    transfer: &'a BoundaryCopyStats,
}

fn pdf_error(error: PdfError) -> JsValue {
    let code = match &error {
        PdfError::Invalid(_) | PdfError::Native(_) => "PDF_INVALID",
        PdfError::Protected => "PDF_PROTECTED",
        PdfError::Signed => "PDF_SIGNED",
        PdfError::Limit => "WASM_MEMORY_LIMIT",
    };
    bridge::error_to_js(BridgeError::new(code, error.to_string()))
}

fn validate_control(control: JsValue, kind: TaskKind) -> Result<TaskControl, JsValue> {
    let context: TaskControl = bridge::from_control(control)?;
    context.validate(kind).map_err(bridge::error_to_js)?;
    Ok(context)
}

fn input_limit(context: &TaskControl) -> u32 {
    context
        .budget
        .max_input_bytes
        .min(context.budget.max_working_bytes / 6)
}

#[wasm_bindgen]
pub async fn inspect_native_pdf(control: JsValue, source: Uint8Array) -> Result<JsValue, JsValue> {
    let context = validate_control(control, TaskKind::Parse)?;
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 2,
        ..Default::default()
    };
    let source = bridge::copy_bytes_in(&source, input_limit(&context), &mut stats)?;
    bridge::yield_to_browser().await?;
    let pages =
        page_tree::inspect_pdf(source.as_slice(), context.budget.max_working_bytes as usize)
            .map_err(pdf_error)?;
    bridge::to_control(&NativeResult {
        context: &context,
        pages: Some(&pages),
        transfer: &stats,
    })
}

#[wasm_bindgen]
pub async fn write_native_pdf(
    control: JsValue,
    source: Option<Uint8Array>,
    plan: JsValue,
) -> Result<JsValue, JsValue> {
    let context = validate_control(control, TaskKind::Export)?;
    let plan: Vec<PdfPageSpec> = bridge::from_control(plan)?;
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 3,
        ..Default::default()
    };
    let source = source
        .map(|bytes| bridge::copy_bytes_in(&bytes, input_limit(&context), &mut stats))
        .transpose()?;
    bridge::yield_to_browser().await?;
    let output = page_tree::write_pdf(
        source.as_ref().map(|source| source.as_slice()),
        &plan,
        context.budget.max_working_bytes as usize,
        context.budget.max_output_bytes as usize,
    )
    .map_err(pdf_error)?;
    let bytes = bridge::copy_bytes_out(&output, &mut stats)?;
    let result = bridge::to_control(&NativeResult {
        context: &context,
        pages: None,
        transfer: &stats,
    })?;
    Reflect::set(&result, &JsValue::from_str("bytes"), bytes.as_ref())?;
    Ok(result)
}

#[cfg(test)]
mod tests {
    use super::{inspect_native_pdf, write_native_pdf};
    use js_sys::{Reflect, Uint8Array};
    use office_wasm_bridge::{self as bridge, CONTROL_VERSION, TaskBudget, TaskControl, TaskKind};
    use serde::Serialize;
    use wasm_bindgen::{JsCast, JsValue};
    use wasm_bindgen_test::{wasm_bindgen_test, wasm_bindgen_test_configure};

    wasm_bindgen_test_configure!(run_in_browser);

    #[derive(Serialize)]
    #[serde(rename_all = "camelCase")]
    struct Blank {
        source_index: Option<usize>,
        width: f64,
        height: f64,
        rotation: i32,
    }

    #[wasm_bindgen_test]
    async fn native_pdf_worker_boundary_reopens_written_page_and_reports_copy_counts() {
        let control = TaskControl {
            protocol_version: CONTROL_VERSION,
            request_id: "pdf-boundary".into(),
            unit_id: "pdf-fixture".into(),
            base_revision: 0,
            kind: TaskKind::Export,
            budget: TaskBudget {
                max_input_bytes: 65_536,
                max_output_bytes: 65_536,
                max_working_bytes: 1024 * 1024,
            },
        };
        let plan = bridge::to_control(&[Blank {
            source_index: None,
            width: 360.0,
            height: 540.0,
            rotation: 90,
        }])
        .unwrap();
        let wrote = write_native_pdf(bridge::to_control(&control).unwrap(), None, plan)
            .await
            .unwrap();
        let bytes = Reflect::get(&wrote, &JsValue::from_str("bytes"))
            .unwrap()
            .dyn_into::<Uint8Array>()
            .unwrap();
        let output_length = bytes.length();
        let read = inspect_native_pdf(
            bridge::to_control(&TaskControl {
                kind: TaskKind::Parse,
                ..control
            })
            .unwrap(),
            bytes,
        )
        .await
        .unwrap();
        let pages = Reflect::get(&read, &JsValue::from_str("pages")).unwrap();
        let page = Reflect::get_u32(&pages, 0).unwrap();
        assert_eq!(
            Reflect::get(&page, &JsValue::from_str("width"))
                .unwrap()
                .as_f64(),
            Some(360.0)
        );
        assert_eq!(
            Reflect::get(&page, &JsValue::from_str("rotation"))
                .unwrap()
                .as_f64(),
            Some(90.0)
        );
        let transfer = Reflect::get(&read, &JsValue::from_str("transfer")).unwrap();
        let input_bytes = Reflect::get(&transfer, &JsValue::from_str("inputBytes")).unwrap();
        assert_eq!(input_bytes.as_f64(), Some(f64::from(output_length)));
    }
}
