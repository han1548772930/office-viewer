use crate::ComputeError;
use crate::goal_seek::{GoalSeek, GoalSeekParams, GoalSeekState};
use office_wasm_bridge::{self as bridge, BoundaryCopyStats, BridgeError, TaskControl, TaskKind};
use serde::Deserialize;
use wasm_bindgen::prelude::*;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Control {
    context: TaskControl,
    params: GoalSeekParams,
}
fn js_error(error: ComputeError) -> JsValue {
    bridge::error_to_js(BridgeError::new(error.code, error.message))
}
#[wasm_bindgen]
/// Owned bounded search state; JS must free it when finished or cancelled.
pub struct GoalSeekOwner {
    inner: GoalSeek,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}
#[wasm_bindgen]
/// Construct a search from a typed control DTO under the shared task budget.
pub fn create_goal_seek(control: JsValue) -> Result<GoalSeekOwner, JsValue> {
    let control: Control = bridge::from_control(control)?;
    control
        .context
        .validate(TaskKind::GoalSeek)
        .map_err(bridge::error_to_js)?;
    control
        .context
        .budget
        .check_working(std::mem::size_of::<GoalSeekOwner>())
        .map_err(bridge::error_to_js)?;
    Ok(GoalSeekOwner {
        inner: GoalSeek::new(control.params).map_err(js_error)?,
        context: control.context,
        transfer: BoundaryCopyStats {
            control_dto_conversions: 1,
            ..Default::default()
        },
    })
}
#[wasm_bindgen]
impl GoalSeekOwner {
    /// Read a structured state, accounting for the DTO conversion.
    pub fn state(&mut self) -> Result<JsValue, JsValue> {
        self.output(self.inner.state())
    }
    /// Advance with one scalar result; no workbook crosses the Rust boundary.
    pub fn observe(&mut self, value: f64) -> Result<JsValue, JsValue> {
        let state = self.inner.observe(value).map_err(js_error)?;
        self.output(state)
    }
    /// Retain the last valid trial and mark an unfinished search stopped.
    pub fn stop(&mut self) -> Result<JsValue, JsValue> {
        let state = self.inner.stop();
        self.output(state)
    }
    /// Return the matching context and actual typed control conversions.
    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        self.transfer.control_dto_conversions += 1;
        bridge::to_control(
            &serde_json::json!({ "context": self.context, "transfer": self.transfer }),
        )
    }
}

#[cfg(test)]
#[path = "goal_seek_wasm_tests.rs"]
mod tests;
impl GoalSeekOwner {
    fn output(&mut self, state: GoalSeekState) -> Result<JsValue, JsValue> {
        self.transfer.control_dto_conversions += 1;
        bridge::to_control(&state)
    }
}
