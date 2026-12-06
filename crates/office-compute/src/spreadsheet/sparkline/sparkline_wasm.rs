use crate::{ComputeError, SparklineSamples, SparklineSamplesParams, SparklineSamplesResult};
use js_sys::{Float64Array, Uint8Array, Uint32Array};
use office_wasm_bridge::{
    BoundaryCopyStats, BridgeError, TaskControl, TaskKind, copy_bytes_in, copy_bytes_out,
    copy_indices_in, copy_indices_out, copy_numbers_in, copy_numbers_out, error_to_js,
    from_control, reject_linear_memory_input, to_control,
};
use serde::{Deserialize, Serialize};
use wasm_bindgen::prelude::*;

fn js_error(error: ComputeError) -> JsValue {
    error_to_js(BridgeError::new(error.code, error.message))
}
fn consumed() -> JsValue {
    js_error(ComputeError::new(
        "COMPUTE_RESULT_CONSUMED",
        "Sparkline sample owner was consumed",
    ))
}
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct SparklineControl {
    context: TaskControl,
    params: SparklineSamplesParams,
}
#[wasm_bindgen]
pub struct SparklineSamplesStepper {
    inner: Option<SparklineSamples>,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}
#[wasm_bindgen]
pub fn create_sparkline_samples(
    values: Float64Array,
    states: Uint8Array,
    dates: Float64Array,
    offsets: Uint32Array,
    control: JsValue,
) -> Result<SparklineSamplesStepper, JsValue> {
    for buffer in [
        values.buffer(),
        states.buffer(),
        dates.buffer(),
        offsets.buffer(),
    ] {
        reject_linear_memory_input(&buffer)?;
    }
    let control: SparklineControl = from_control(control)?;
    control
        .context
        .validate(TaskKind::SparklineSamples)
        .map_err(error_to_js)?;
    let memory = control.params.memory_estimate().map_err(js_error)?;
    control
        .context
        .budget
        .check_input(memory.input_bytes)
        .map_err(error_to_js)?;
    control
        .context
        .budget
        .check_output(memory.output_bytes)
        .map_err(error_to_js)?;
    control
        .context
        .budget
        .check_working(memory.estimated_peak_bytes)
        .map_err(error_to_js)?;
    let length: usize = control
        .params
        .series
        .iter()
        .map(|series| series.source_count)
        .sum();
    if values.length() as usize != length
        || states.length() as usize != length
        || dates.length() as usize != length
        || offsets.length() as usize != control.params.series.len() + 1
    {
        return Err(js_error(ComputeError::invalid(
            "Sparkline typed input length mismatch",
        )));
    }
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    let values = copy_numbers_in(
        &values,
        control.context.budget.max_input_bytes,
        &mut transfer,
    )?;
    let states = copy_bytes_in(
        &states,
        control.context.budget.max_input_bytes,
        &mut transfer,
    )?;
    let dates = copy_numbers_in(
        &dates,
        control.context.budget.max_input_bytes,
        &mut transfer,
    )?;
    let offsets = copy_indices_in(
        &offsets,
        control.context.budget.max_input_bytes,
        &mut transfer,
    )?;
    let inner = SparklineSamples::new(
        values,
        states,
        dates,
        offsets,
        control.params,
        control.context.budget.max_working_bytes as usize,
    )
    .map_err(js_error)?;
    Ok(SparklineSamplesStepper {
        inner: Some(inner),
        context: control.context,
        transfer,
    })
}
#[wasm_bindgen]
impl SparklineSamplesStepper {
    pub fn step(&mut self, budget: u32) -> Result<bool, JsValue> {
        match self.inner.as_mut().ok_or_else(consumed)?.step(budget) {
            Ok(done) => Ok(done),
            Err(error) => {
                self.inner = None;
                Err(js_error(error))
            }
        }
    }
    pub fn progress(&self) -> Result<f64, JsValue> {
        Ok(self.inner.as_ref().ok_or_else(consumed)?.progress())
    }
    pub fn finish(&mut self) -> Result<SparklineSamplesOwnedResult, JsValue> {
        let result = self
            .inner
            .as_mut()
            .ok_or_else(consumed)?
            .take_result()
            .map_err(js_error)?;
        self.inner = None;
        Ok(SparklineSamplesOwnedResult {
            result,
            context: self.context.clone(),
            transfer: self.transfer.clone(),
        })
    }
}
#[wasm_bindgen]
pub struct SparklineSamplesOwnedResult {
    result: SparklineSamplesResult,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}
impl SparklineSamplesOwnedResult {
    fn byte_length(&self) -> Result<usize, JsValue> {
        let mut bytes = 0usize;
        for (length, size) in [
            (self.result.values.len(), 8),
            (self.result.x.len(), 8),
            (self.result.indices.len(), 4),
            (self.result.flags.len(), 1),
            (self.result.offsets.len(), 4),
        ] {
            bytes = bytes
                .checked_add(
                    length
                        .checked_mul(size)
                        .ok_or_else(|| js_error(ComputeError::memory()))?,
                )
                .ok_or_else(|| js_error(ComputeError::memory()))?;
        }
        Ok(bytes)
    }
    fn check_output_budget(&self) -> Result<(), JsValue> {
        self.context
            .budget
            .check_output(self.byte_length()?)
            .map_err(error_to_js)
    }
}
#[wasm_bindgen]
impl SparklineSamplesOwnedResult {
    pub fn copy_values(&mut self) -> Result<Float64Array, JsValue> {
        self.check_output_budget()?;
        copy_numbers_out(&self.result.values, &mut self.transfer)
    }
    pub fn copy_x(&mut self) -> Result<Float64Array, JsValue> {
        self.check_output_budget()?;
        copy_numbers_out(&self.result.x, &mut self.transfer)
    }
    pub fn copy_indices(&mut self) -> Result<Uint32Array, JsValue> {
        self.check_output_budget()?;
        copy_indices_out(&self.result.indices, &mut self.transfer)
    }
    pub fn copy_flags(&mut self) -> Result<Uint8Array, JsValue> {
        self.check_output_budget()?;
        copy_bytes_out(&self.result.flags, &mut self.transfer)
    }
    pub fn copy_offsets(&mut self) -> Result<Uint32Array, JsValue> {
        self.check_output_budget()?;
        copy_indices_out(&self.result.offsets, &mut self.transfer)
    }
    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'a> {
            context: &'a TaskControl,
            value_length: usize,
            offset_length: usize,
            byte_length: usize,
            summaries: &'a [crate::SparklineSamplesSummary],
            transfer: &'a BoundaryCopyStats,
        }
        let byte_length = self.byte_length()?;
        self.transfer.control_dto_conversions += 1;
        to_control(&Metadata {
            context: &self.context,
            value_length: self.result.values.len(),
            offset_length: self.result.offsets.len(),
            byte_length,
            summaries: &self.result.summaries,
            transfer: &self.transfer,
        })
    }
}

#[cfg(test)]
mod browser_tests {
    use super::*;
    use wasm_bindgen_test::{wasm_bindgen_test, wasm_bindgen_test_configure};
    wasm_bindgen_test_configure!(run_in_browser);
    #[wasm_bindgen_test]
    fn every_result_buffer_checks_the_full_budget_and_can_retry() {
        let context = TaskControl {
            protocol_version: office_wasm_bridge::CONTROL_VERSION,
            request_id: "sparkline-budget".into(),
            unit_id: "book".into(),
            base_revision: 1,
            kind: TaskKind::SparklineSamples,
            budget: Default::default(),
        };
        let control = to_control(&serde_json::json!({ "context": context,
            "params": { "series": [{ "sourceCount": 2, "type": "line", "emptyCells": "gap",
                "nonNumericCells": "connect", "containHiddenCells": false, "dateAxis": false, "maxPoints": 4 }] } }))
            .expect("sample control must serialize");
        let mut owner = create_sparkline_samples(
            Float64Array::from(&[2.0, 3.0][..]),
            Uint8Array::from(&[1, 1][..]),
            Float64Array::new_with_length(2),
            Uint32Array::from(&[0, 2][..]),
            control,
        )
        .expect("two samples fit the default budget");
        while !owner.step(1).expect("bounded samples must complete") {}
        let mut result = owner.finish().expect("result remains independently owned");
        result.context.budget.max_output_bytes = 49;
        assert!(
            result.copy_values().is_err(),
            "values must check all 50 output bytes"
        );
        assert!(result.copy_x().is_err(), "x must check the combined output");
        assert!(
            result.copy_indices().is_err(),
            "indices must check the combined output"
        );
        assert!(
            result.copy_flags().is_err(),
            "flags must check the combined output"
        );
        assert!(
            result.copy_offsets().is_err(),
            "offsets must check the combined output"
        );
        assert_eq!(result.transfer.output_copies, 0);
        result.context.budget.max_output_bytes = 50;
        let memory: js_sys::WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
        let _ = memory.grow(1);
        let values = result
            .copy_values()
            .expect("budget rejection preserves the result");
        let x = result.copy_x().expect("x is available after memory growth");
        let indices = result.copy_indices().expect("indices survive retry");
        let flags = result.copy_flags().expect("flags survive retry");
        let offsets = result.copy_offsets().expect("offsets survive retry");
        assert_eq!(result.transfer.output_copies, 5);
        assert_eq!(result.transfer.output_bytes, 50);
        drop(result);
        assert_eq!(values.to_vec(), vec![2.0, 3.0]);
        assert_eq!(x.to_vec(), vec![0.0, 1.0]);
        assert_eq!(indices.to_vec(), vec![0, 1]);
        assert_eq!(offsets.to_vec(), vec![0, 2]);
        assert_ne!(flags.get_index(1), 0);
    }
    #[wasm_bindgen_test]
    fn empty_and_hidden_series_count_only_nonempty_copies() {
        for source_count in [0, 3] {
            let context = TaskControl {
                protocol_version: office_wasm_bridge::CONTROL_VERSION,
                request_id: "empty-sparkline".into(),
                unit_id: "book".into(),
                base_revision: 7,
                kind: TaskKind::SparklineSamples,
                budget: Default::default(),
            };
            let control = office_wasm_bridge::to_control(&serde_json::json!({
                "context": context, "params": { "series": [{ "sourceCount": source_count,
                    "type": "line", "emptyCells": "gap", "nonNumericCells": "connect",
                    "containHiddenCells": false, "dateAxis": false, "maxPoints": 16 }] }
            }))
            .expect("empty and hidden task metadata must serialize");
            let states = vec![16_u8; source_count as usize];
            let mut owner = create_sparkline_samples(
                Float64Array::new_with_length(source_count),
                Uint8Array::from(states.as_slice()),
                Float64Array::new_with_length(source_count),
                Uint32Array::from(&[0, source_count][..]),
                control,
            )
            .expect("empty and hidden samples must create an owner");
            while !owner.step(1).expect("sample boundaries must advance") {}
            let mut result = owner.finish().expect("empty series must complete normally");
            let values = result
                .copy_values()
                .expect("empty values must be transferable");
            let x = result
                .copy_x()
                .expect("empty positions must be transferable");
            let indices = result
                .copy_indices()
                .expect("empty indices must be transferable");
            let flags = result
                .copy_flags()
                .expect("empty flags must be transferable");
            let offsets = result
                .copy_offsets()
                .expect("offset sentinels must be retained");
            let metadata: serde_json::Value = office_wasm_bridge::from_control(
                result.metadata().expect("copy counts must be available"),
            )
            .expect("copy metadata must deserialize");
            assert_eq!(
                [
                    values.length(),
                    x.length(),
                    indices.length(),
                    flags.length()
                ],
                [0; 4]
            );
            assert_eq!(offsets.length(), 2);
            assert_eq!(
                metadata["transfer"]["inputCopies"],
                if source_count == 0 { 1 } else { 4 }
            );
            assert_eq!(metadata["transfer"]["outputCopies"], 1);
            assert_eq!(metadata["transfer"]["outputBytes"], 8);
        }
    }
    #[wasm_bindgen_test]
    fn all_returned_buffers_survive_owner_release_and_memory_growth() {
        let context = TaskControl {
            protocol_version: office_wasm_bridge::CONTROL_VERSION,
            request_id: "sparkline-owner".into(),
            unit_id: "book".into(),
            base_revision: 4,
            kind: TaskKind::SparklineSamples,
            budget: Default::default(),
        };
        let params = serde_json::json!({ "series": [{ "sourceCount": 3, "type": "line", "emptyCells": "gap", "nonNumericCells": "connect",
            "containHiddenCells": false, "dateAxis": false, "maxPoints": 16 }] });
        let control =
            to_control(&serde_json::json!({ "context": context, "params": params })).unwrap();
        let mut stepper = create_sparkline_samples(
            Float64Array::from(&[1.0, 2.0, 3.0][..]),
            Uint8Array::from(&[1, 1, 1][..]),
            Float64Array::from(&[0.0, 0.0, 0.0][..]),
            Uint32Array::from(&[0, 3][..]),
            control,
        )
        .unwrap();
        while !stepper.step(1).unwrap() {}
        let mut result = stepper.finish().unwrap();
        assert!(stepper.finish().is_err());
        let values = result.copy_values().unwrap();
        let positions = result.copy_x().unwrap();
        let indices = result.copy_indices().unwrap();
        let flags = result.copy_flags().unwrap();
        let offsets = result.copy_offsets().unwrap();
        let memory: js_sys::WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
        for buffer in [
            values.buffer(),
            positions.buffer(),
            indices.buffer(),
            flags.buffer(),
            offsets.buffer(),
        ] {
            assert!(!js_sys::Object::is(&buffer, &memory.buffer()));
        }
        drop(result);
        drop(stepper);
        let _ = memory.grow(1);
        assert_eq!(values.get_index(2), 3.0);
        assert_eq!(positions.get_index(1), 0.5);
        assert_eq!(indices.get_index(2), 2);
        assert_eq!(offsets.get_index(1), 3);
        assert_ne!(flags.get_index(0), 0);
    }
    #[wasm_bindgen_test]
    fn linear_memory_inputs_cannot_enter_the_transfer_protocol() {
        let data = vec![1.0];
        let unsafe_view = unsafe { Float64Array::view(&data) };
        assert!(
            create_sparkline_samples(
                unsafe_view,
                Uint8Array::new_with_length(1),
                Float64Array::new_with_length(1),
                Uint32Array::from(&[0, 1][..]),
                JsValue::NULL
            )
            .is_err()
        );
    }
}
