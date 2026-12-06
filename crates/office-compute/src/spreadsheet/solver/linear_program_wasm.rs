use crate::ComputeError;
use crate::linear_program::{LinearProgram, LinearProgramParams};
use js_sys::Float64Array;
use office_wasm_bridge::{self as bridge, BoundaryCopyStats, BridgeError, TaskControl, TaskKind};
use serde::Deserialize;
use wasm_bindgen::prelude::*;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Control {
    context: TaskControl,
    params: LinearProgramParams,
}
fn js_error(error: ComputeError) -> JsValue {
    bridge::error_to_js(BridgeError::new(error.code, error.message))
}

#[wasm_bindgen]
/// Single retained tableau. Call `free` on completion, cancellation or failure.
pub struct LinearProgramOwner {
    inner: LinearProgram,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}
#[wasm_bindgen]
/// Copy one row-major coefficient matrix after shape and peak-budget checks.
pub fn create_linear_program(
    input: Float64Array,
    control: JsValue,
) -> Result<LinearProgramOwner, JsValue> {
    let control: Control = bridge::from_control(control)?;
    control
        .context
        .validate(TaskKind::Solver)
        .map_err(bridge::error_to_js)?;
    let (bytes, output, peak) = control.params.memory().map_err(js_error)?;
    control
        .context
        .budget
        .check_input(bytes)
        .map_err(bridge::error_to_js)?;
    control
        .context
        .budget
        .check_output(output)
        .map_err(bridge::error_to_js)?;
    control
        .context
        .budget
        .check_working(peak)
        .map_err(bridge::error_to_js)?;
    if input.length() as usize != bytes / 8 {
        return Err(js_error(ComputeError::invalid(
            "Linear program input shape mismatch",
        )));
    }
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    let input = bridge::copy_numbers_in(
        &input,
        control.context.budget.max_input_bytes,
        &mut transfer,
    )?;
    let inner = LinearProgram::new(
        input,
        control.params,
        control.context.budget.max_working_bytes as usize,
    )
    .map_err(js_error)?;
    Ok(LinearProgramOwner {
        inner,
        context: control.context,
        transfer,
    })
}
#[wasm_bindgen]
impl LinearProgramOwner {
    /// Inspect progress without copying the variable vector.
    pub fn state(&mut self) -> Result<JsValue, JsValue> {
        self.transfer.control_dto_conversions += 1;
        bridge::to_control(&self.inner.state())
    }
    /// Advance bounded work, allowing the Worker to yield between calls.
    pub fn step(&mut self, operations: u32) -> Result<JsValue, JsValue> {
        let state = self.inner.step(operations).map_err(js_error)?;
        self.transfer.control_dto_conversions += 1;
        bridge::to_control(&state)
    }
    /// Independent output survives owner release and linear-memory growth.
    /// A failed copy leaves the tableau available for retry.
    pub fn copy_solution(&mut self) -> Result<Float64Array, JsValue> {
        let values = self.inner.solution().map_err(js_error)?;
        self.context
            .budget
            .check_output(std::mem::size_of_val(values))
            .map_err(bridge::error_to_js)?;
        bridge::copy_numbers_out(values, &mut self.transfer)
    }
    /// Actual boundary copies and typed control conversions.
    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        self.transfer.control_dto_conversions += 1;
        bridge::to_control(
            &serde_json::json!({ "context": self.context, "transfer": self.transfer }),
        )
    }
}

#[cfg(test)]
#[path = "linear_program_wasm_tests.rs"]
mod tests;
