//! Typed-array ownership adapter for the text-to-columns compute domain.

use crate::{ComputeError, text_to_columns};
use js_sys::Uint32Array;
use office_wasm_bridge::{BoundaryCopyStats, BridgeError, TaskControl, TaskKind};
use serde::{Deserialize, Serialize};
use wasm_bindgen::prelude::*;

fn js_error(error: ComputeError) -> JsValue {
    office_wasm_bridge::error_to_js(BridgeError::new(error.code, error.message))
}

fn consumed() -> JsValue {
    js_error(ComputeError::new(
        "COMPUTE_RESULT_CONSUMED",
        "Text-to-columns owner was consumed",
    ))
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Control {
    context: TaskControl,
    params: text_to_columns::TextToColumnsParams,
}

#[wasm_bindgen]
pub struct TextToColumnsStepper {
    inner: Option<text_to_columns::TextToColumns>,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}

/// Copies two independent inputs into an owned, cancellable parsing plan.
#[wasm_bindgen]
pub fn create_text_to_columns(
    text: Uint32Array,
    offsets: Uint32Array,
    control: JsValue,
) -> Result<TextToColumnsStepper, JsValue> {
    let control: Control = office_wasm_bridge::from_control(control)?;
    control
        .context
        .validate(TaskKind::TextToColumns)
        .map_err(office_wasm_bridge::error_to_js)?;
    let memory = control.params.memory_estimate().map_err(js_error)?;
    control
        .context
        .budget
        .check_input(memory.input_bytes)
        .map_err(office_wasm_bridge::error_to_js)?;
    control
        .context
        .budget
        .check_output(memory.output_bytes)
        .map_err(office_wasm_bridge::error_to_js)?;
    control
        .context
        .budget
        .check_working(memory.estimated_peak_bytes)
        .map_err(office_wasm_bridge::error_to_js)?;
    if text.length() as usize != control.params.text_units
        || offsets.length() as usize != control.params.source_rows + 1
    {
        return Err(js_error(ComputeError::invalid(
            "Text input lengths differ from control",
        )));
    }
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    let text = office_wasm_bridge::copy_indices_in(
        &text,
        control.context.budget.max_input_bytes,
        &mut transfer,
    )?;
    let offsets = office_wasm_bridge::copy_indices_in(
        &offsets,
        control.context.budget.max_input_bytes,
        &mut transfer,
    )?;
    let inner = text_to_columns::TextToColumns::new(
        text,
        offsets,
        control.params,
        control.context.budget.max_working_bytes as usize,
    )
    .map_err(js_error)?;
    Ok(TextToColumnsStepper {
        inner: Some(inner),
        context: control.context,
        transfer,
    })
}

#[wasm_bindgen]
impl TextToColumnsStepper {
    pub fn step(&mut self, budget: u32) -> Result<bool, JsValue> {
        self.inner
            .as_mut()
            .ok_or_else(consumed)?
            .step(budget)
            .map_err(js_error)
    }

    pub fn progress(&self) -> Result<f64, JsValue> {
        Ok(self.inner.as_ref().ok_or_else(consumed)?.progress())
    }

    pub fn finish(&mut self) -> Result<TextToColumnsOwnedResult, JsValue> {
        let result = self
            .inner
            .as_mut()
            .ok_or_else(consumed)?
            .take_result()
            .map_err(js_error)?;
        self.inner = None;
        Ok(TextToColumnsOwnedResult {
            result,
            context: self.context.clone(),
            transfer: self.transfer.clone(),
        })
    }
}

#[wasm_bindgen]
pub struct TextToColumnsOwnedResult {
    result: text_to_columns::TextToColumnsResult,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}

#[wasm_bindgen]
impl TextToColumnsOwnedResult {
    pub fn copy_text(&mut self) -> Result<Uint32Array, JsValue> {
        self.check_output_budget()?;
        office_wasm_bridge::copy_indices_out(&self.result.text, &mut self.transfer)
    }

    pub fn copy_fields(&mut self) -> Result<Uint32Array, JsValue> {
        self.check_output_budget()?;
        office_wasm_bridge::copy_indices_out(&self.result.fields, &mut self.transfer)
    }

    pub fn copy_rows(&mut self) -> Result<Uint32Array, JsValue> {
        self.check_output_budget()?;
        office_wasm_bridge::copy_indices_out(&self.result.rows, &mut self.transfer)
    }

    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'a> {
            context: &'a TaskControl,
            byte_length: usize,
            transfer: &'a BoundaryCopyStats,
        }
        self.transfer.control_dto_conversions += 1;
        office_wasm_bridge::to_control(&Metadata {
            context: &self.context,
            byte_length: (self.result.text.len()
                + self.result.fields.len()
                + self.result.rows.len())
                * 4,
            transfer: &self.transfer,
        })
    }
}

impl TextToColumnsOwnedResult {
    fn check_output_budget(&self) -> Result<(), JsValue> {
        self.context
            .budget
            .check_output(
                (self.result.text.len() + self.result.fields.len() + self.result.rows.len()) * 4,
            )
            .map_err(office_wasm_bridge::error_to_js)
    }
}

#[cfg(test)]
mod browser_tests {
    use super::create_text_to_columns;
    use js_sys::Uint32Array;
    use office_wasm_bridge::{TaskControl, TaskKind};
    use wasm_bindgen::JsCast;
    use wasm_bindgen_test::{wasm_bindgen_test, wasm_bindgen_test_configure};

    wasm_bindgen_test_configure!(run_in_browser);

    #[wasm_bindgen_test]
    fn empty_output_counts_only_nonempty_boundary_copies() {
        let context = TaskControl {
            protocol_version: office_wasm_bridge::CONTROL_VERSION,
            request_id: "empty-fields".into(),
            unit_id: "book".into(),
            base_revision: 0,
            kind: TaskKind::TextToColumns,
            budget: Default::default(),
        };
        let control = office_wasm_bridge::to_control(&serde_json::json!({
            "context": context, "params": { "sourceRows": 1, "textUnits": 2,
                "delimiters": [44], "qualifier": 0, "collapse": false,
                "maxColumns": 3, "maxOutputCells": 3 }
        }))
        .expect("empty-field task control must serialize");
        let mut owner = create_text_to_columns(
            Uint32Array::from(&[44, 44][..]),
            Uint32Array::from(&[0, 2][..]),
            control,
        )
        .expect("delimiter-only input must create an owner");
        while !owner.step(1).expect("empty fields must advance normally") {}
        let mut result = owner.finish().expect("empty field output must complete");
        let text = result
            .copy_text()
            .expect("empty text still has an independent buffer");
        let fields = result
            .copy_fields()
            .expect("field sentinels must be copied");
        let rows = result.copy_rows().expect("row sentinels must be copied");
        let metadata: serde_json::Value = office_wasm_bridge::from_control(
            result.metadata().expect("copy metadata must be available"),
        )
        .expect("metadata must deserialize");
        assert_eq!(text.length(), 0);
        assert_eq!(fields.length(), 4);
        assert_eq!(rows.get_index(1), 3);
        assert_eq!(metadata["transfer"]["inputCopies"], 2);
        assert_eq!(metadata["transfer"]["outputCopies"], 2);
        assert_eq!(metadata["transfer"]["outputBytes"], 24);
    }

    #[wasm_bindgen_test]
    fn output_is_independent_after_release_and_memory_growth() {
        let context = TaskControl {
            protocol_version: office_wasm_bridge::CONTROL_VERSION,
            request_id: "split-owner".into(),
            unit_id: "book".into(),
            base_revision: 2,
            kind: TaskKind::TextToColumns,
            budget: Default::default(),
        };
        let control = office_wasm_bridge::to_control(&serde_json::json!({
            "context": context, "params": { "sourceRows": 1, "textUnits": 3,
                "delimiters": [44], "qualifier": 0, "collapse": false,
                "maxColumns": 10, "maxOutputCells": 4 }
        }))
        .expect("valid control must serialize");
        let mut owner = create_text_to_columns(
            Uint32Array::from(&[97, 44, 98][..]),
            Uint32Array::from(&[0, 3][..]),
            control,
        )
        .expect("typed inputs must create an owner");
        while !owner
            .step(1)
            .expect("bounded steps must preserve parser state")
        {}
        let mut result = owner.finish().expect("complete result must be available");
        let text = result.copy_text().expect("text copy must succeed");
        let fields = result.copy_fields().expect("field copy must succeed");
        let rows = result.copy_rows().expect("row copy must succeed");
        let memory: js_sys::WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
        for buffer in [text.buffer(), fields.buffer(), rows.buffer()] {
            assert!(
                !js_sys::Object::is(&buffer, &memory.buffer()),
                "transferable output must never alias linear memory"
            );
        }
        drop(result);
        drop(owner);
        let _ = memory.grow(1);
        assert_eq!(text.get_index(1), 98);
        assert_eq!(fields.get_index(2), 2);
        assert_eq!(rows.get_index(1), 2);
    }

    #[wasm_bindgen_test]
    fn file_record_rows_and_failed_output_budget_keep_owner_retryable() {
        let context = TaskControl {
            protocol_version: office_wasm_bridge::CONTROL_VERSION,
            request_id: "file-records".into(),
            unit_id: "book".into(),
            base_revision: 4,
            kind: TaskKind::TextToColumns,
            budget: Default::default(),
        };
        let control = office_wasm_bridge::to_control(&serde_json::json!({
            "context": context, "params": { "sourceRows": 1, "textUnits": 4,
                "delimiters": [44], "qualifier": 34, "collapse": false,
                "maxColumns": 3, "maxOutputCells": 5, "recordRows": 2 }
        }))
        .expect("file record control must serialize");
        let mut owner = create_text_to_columns(
            Uint32Array::from(&[97, 10, 98, 10][..]),
            Uint32Array::from(&[0, 4][..]),
            control,
        )
        .expect("file input must create the shared parser");
        while !owner.step(1).expect("file rows must survive bounded steps") {}
        let mut result = owner.finish().expect("file output must be complete");
        result.context.budget.max_output_bytes = 1;
        assert!(
            result.copy_rows().is_err(),
            "the entire result budget is checked before copying"
        );
        assert_eq!(result.transfer.output_copies, 0);
        result.context.budget.max_output_bytes = 1024;
        let rows = result
            .copy_rows()
            .expect("failed budget checks must preserve the owner");
        assert_eq!(rows.length(), 3);
        assert_eq!(rows.get_index(2), 2);
        let text = result
            .copy_text()
            .expect("text is still available after retry");
        drop(result);
        let memory: js_sys::WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
        let _ = memory.grow(1);
        assert_eq!(text.get_index(1), 98);
    }
}
