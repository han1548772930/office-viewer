use crate::{ComputeError, FormulaNumeric, FormulaNumericParams, FormulaNumericResult};
use js_sys::Float64Array;
use office_wasm_bridge::{BoundaryCopyStats, BridgeError, TaskControl, TaskKind, copy_numbers_in, copy_numbers_out,
    error_to_js, from_control, reject_linear_memory_input, to_control};
use serde::{Deserialize, Serialize};
use wasm_bindgen::prelude::*;

fn js_error(error: ComputeError) -> JsValue { error_to_js(BridgeError::new(error.code, error.message)) }
fn consumed() -> JsValue { js_error(ComputeError::new("COMPUTE_RESULT_CONSUMED", "Formula numeric owner was consumed")) }
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct FormulaControl { context: TaskControl, params: FormulaNumericParams }

#[wasm_bindgen]
pub struct FormulaNumericStepper { inner: Option<FormulaNumeric>, context: TaskControl, transfer: BoundaryCopyStats }
#[wasm_bindgen]
pub fn create_formula_numeric(left: Float64Array, right: Float64Array, control: JsValue) -> Result<FormulaNumericStepper, JsValue> {
    reject_linear_memory_input(&left.buffer())?; reject_linear_memory_input(&right.buffer())?;
    let control: FormulaControl = from_control(control)?;
    control.context.validate(TaskKind::FormulaNumeric).map_err(error_to_js)?;
    let (left_length, right_length, _, _) = control.params.lengths().map_err(js_error)?;
    if left.length() as usize != left_length || right.length() as usize != right_length { return Err(js_error(ComputeError::invalid("Formula numeric block length mismatch"))); }
    let memory = control.params.memory_estimate().map_err(js_error)?;
    control.context.budget.check_input(memory.input_bytes).map_err(error_to_js)?;
    control.context.budget.check_output(memory.output_bytes).map_err(error_to_js)?;
    control.context.budget.check_working(memory.estimated_peak_bytes).map_err(error_to_js)?;
    let mut transfer = BoundaryCopyStats { control_dto_conversions: 1, ..Default::default() };
    let left = copy_numbers_in(&left, control.context.budget.max_input_bytes, &mut transfer)?;
    let right = copy_numbers_in(&right, control.context.budget.max_input_bytes, &mut transfer)?;
    let inner = FormulaNumeric::new(left, right, control.params, control.context.budget.max_working_bytes as usize).map_err(js_error)?;
    Ok(FormulaNumericStepper { inner: Some(inner), context: control.context, transfer })
}
#[wasm_bindgen]
impl FormulaNumericStepper {
    pub fn step(&mut self, budget: u32) -> Result<bool, JsValue> { self.inner.as_mut().ok_or_else(consumed)?.step(budget).map_err(js_error) }
    pub fn progress(&self) -> Result<f64, JsValue> { Ok(self.inner.as_ref().ok_or_else(consumed)?.progress()) }
    pub fn finish(&mut self) -> Result<FormulaNumericOwnedResult, JsValue> {
        let result = self.inner.as_mut().ok_or_else(consumed)?.take_result().map_err(js_error)?;
        self.inner = None;
        Ok(FormulaNumericOwnedResult { result, context: self.context.clone(), transfer: self.transfer.clone() })
    }
}
#[wasm_bindgen]
pub struct FormulaNumericOwnedResult { result: FormulaNumericResult, context: TaskControl, transfer: BoundaryCopyStats }
#[wasm_bindgen]
impl FormulaNumericOwnedResult {
    pub fn copy_values(&mut self) -> Result<Float64Array, JsValue> {
        self.context.budget.check_output(self.result.values.len() * 8).map_err(error_to_js)?;
        copy_numbers_out(&self.result.values, &mut self.transfer)
    }
    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'a> { context: &'a TaskControl, value_length: usize, byte_length: usize, status: u8, transfer: &'a BoundaryCopyStats }
        self.transfer.control_dto_conversions += 1;
        to_control(&Metadata { context: &self.context, value_length: self.result.values.len(), byte_length: self.result.values.len() * 8,
            status: self.result.status, transfer: &self.transfer })
    }
}

#[cfg(test)]
mod browser_tests {
    use super::*;
    use wasm_bindgen_test::*;
    wasm_bindgen_test_configure!(run_in_browser);
    #[wasm_bindgen_test]
    fn frequency_output_is_sized_by_dictionary_and_owned_by_caller() {
        let context = TaskControl { protocol_version: office_wasm_bridge::CONTROL_VERSION, request_id: "frequency".into(),
            unit_id: "workbook".into(), base_revision: 4, kind: TaskKind::FormulaNumeric, budget: Default::default() };
        let control = to_control(&serde_json::json!({ "context": context, "params": {
            "operation": "frequencies", "rows": 4, "columns": 2, "rightColumns": 0, "constant": false
        }})).unwrap();
        let input = Float64Array::from(&[1.0, 0.0, 1.0, 1.0][..]);
        let mut stepper = create_formula_numeric(input.clone(), Float64Array::new_with_length(0), control).unwrap();
        input.set_index(0, 0.0);
        assert!(!stepper.step(1).unwrap());
        while !stepper.step(1).unwrap() {}
        let mut result = stepper.finish().unwrap();
        assert!(stepper.finish().is_err());
        let values = result.copy_values().unwrap();
        drop(result);
        assert_eq!(values.to_vec(), vec![1.0, 3.0]);
    }
    #[wasm_bindgen_test]
    fn output_has_independent_ownership_and_survives_owner_release() {
        let context = TaskControl { protocol_version: office_wasm_bridge::CONTROL_VERSION, request_id: "numeric-lease".into(),
            unit_id: "workbook".into(), base_revision: 3, kind: TaskKind::FormulaNumeric, budget: Default::default() };
        let params = FormulaNumericParams { operation: crate::FormulaNumericOperation::Multiply, rows: 1, columns: 2, right_columns: 1, constant: false };
        let control = to_control(&serde_json::json!({ "context": context, "params": params })).unwrap();
        let mut stepper = create_formula_numeric(Float64Array::from(&[2.0, 3.0][..]), Float64Array::from(&[4.0, 5.0][..]), control).unwrap();
        while !stepper.step(1).unwrap() {}
        let mut result = stepper.finish().unwrap();
        let values = result.copy_values().unwrap();
        let memory: js_sys::WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
        assert!(!js_sys::Object::is(&values.buffer(), &memory.buffer()));
        drop(result); drop(stepper);
        assert_eq!(values.get_index(0), 23.0);
    }
}
