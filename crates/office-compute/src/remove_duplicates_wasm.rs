use crate::{
    ComputeError,
    remove_duplicates::{RemoveDuplicates, RemoveDuplicatesParams},
};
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
        "Duplicate row owner was consumed",
    ))
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Control {
    context: TaskControl,
    params: RemoveDuplicatesParams,
}

#[wasm_bindgen]
pub struct RemoveDuplicatesStepper {
    inner: Option<RemoveDuplicates>,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}

#[wasm_bindgen]
pub fn create_remove_duplicates(
    keys: Uint32Array,
    control: JsValue,
) -> Result<RemoveDuplicatesStepper, JsValue> {
    let control: Control = office_wasm_bridge::from_control(control)?;
    control
        .context
        .validate(TaskKind::RemoveDuplicates)
        .map_err(office_wasm_bridge::error_to_js)?;
    let (input, output, working) = control.params.memory().map_err(js_error)?;
    control
        .context
        .budget
        .check_input(input)
        .map_err(office_wasm_bridge::error_to_js)?;
    control
        .context
        .budget
        .check_output(output)
        .map_err(office_wasm_bridge::error_to_js)?;
    control
        .context
        .budget
        .check_working(working)
        .map_err(office_wasm_bridge::error_to_js)?;
    if keys.length() as usize != input / 4 {
        return Err(js_error(ComputeError::invalid(
            "Duplicate key length differs from control",
        )));
    }
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    let keys = office_wasm_bridge::copy_indices_in(
        &keys,
        control.context.budget.max_input_bytes,
        &mut transfer,
    )?;
    let inner = RemoveDuplicates::new(
        keys,
        control.params,
        control.context.budget.max_working_bytes as usize,
    )
    .map_err(js_error)?;
    Ok(RemoveDuplicatesStepper {
        inner: Some(inner),
        context: control.context,
        transfer,
    })
}

#[wasm_bindgen]
impl RemoveDuplicatesStepper {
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
    pub fn finish(&mut self) -> Result<RemoveDuplicatesOwnedResult, JsValue> {
        let indices = self
            .inner
            .as_mut()
            .ok_or_else(consumed)?
            .take_result()
            .map_err(js_error)?;
        self.inner = None;
        Ok(RemoveDuplicatesOwnedResult {
            indices,
            context: self.context.clone(),
            transfer: self.transfer.clone(),
        })
    }
}

#[wasm_bindgen]
pub struct RemoveDuplicatesOwnedResult {
    indices: Vec<u32>,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}
#[wasm_bindgen]
impl RemoveDuplicatesOwnedResult {
    pub fn copy_indices(&mut self) -> Result<Uint32Array, JsValue> {
        self.context
            .budget
            .check_output(self.indices.len() * 4)
            .map_err(office_wasm_bridge::error_to_js)?;
        office_wasm_bridge::copy_indices_out(&self.indices, &mut self.transfer)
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
            byte_length: self.indices.len() * 4,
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
    fn rejected_output_budget_preserves_stable_indices_for_retry() {
        let context = TaskControl {
            protocol_version: office_wasm_bridge::CONTROL_VERSION,
            request_id: "dedup-budget".into(),
            unit_id: "book".into(),
            base_revision: 1,
            kind: TaskKind::RemoveDuplicates,
            budget: Default::default(),
        };
        let control = office_wasm_bridge::to_control(&serde_json::json!({ "context": context,
            "params": { "rowCount": 3, "columnCount": 1 } }))
        .expect("task control must serialize");
        let mut owner = create_remove_duplicates(Uint32Array::from(&[7, 7, 9][..]), control)
            .expect("duplicate fixture must fit the default budget");
        while !owner.step(1).expect("deduplication must advance") {}
        let mut result = owner.finish().expect("stable indices are ready");
        result.context.budget.max_output_bytes = 7;
        assert!(
            result.copy_indices().is_err(),
            "all eight result bytes must fit before allocation"
        );
        assert_eq!(result.transfer.output_copies, 0);
        result.context.budget.max_output_bytes = 8;
        let indices = result
            .copy_indices()
            .expect("budget failure must preserve the result");
        assert_eq!(indices.to_vec(), vec![0, 2]);
        assert_eq!(result.transfer.output_bytes, 8);
    }

    #[wasm_bindgen_test]
    fn retained_rows_survive_owner_release_and_memory_growth() {
        let context = TaskControl {
            protocol_version: office_wasm_bridge::CONTROL_VERSION,
            request_id: "dedup".into(),
            unit_id: "book".into(),
            base_revision: 3,
            kind: TaskKind::RemoveDuplicates,
            budget: Default::default(),
        };
        let control = office_wasm_bridge::to_control(&serde_json::json!({ "context": context, "params": { "rowCount": 3, "columnCount": 2 } })).unwrap();
        let mut owner =
            create_remove_duplicates(Uint32Array::from(&[1, 2, 1, 2, 2, 1][..]), control).unwrap();
        assert!(owner.finish().is_err());
        while !owner.step(1).unwrap() {}
        let mut result = owner.finish().unwrap();
        assert!(owner.finish().is_err());
        let indices = result.copy_indices().unwrap();
        let metadata: serde_json::Value =
            office_wasm_bridge::from_control(result.metadata().unwrap()).unwrap();
        assert_eq!(metadata["transfer"]["inputBytes"], 24);
        assert_eq!(metadata["transfer"]["outputBytes"], 8);
        let memory: js_sys::WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
        assert!(!js_sys::Object::is(&indices.buffer(), &memory.buffer()));
        drop(result);
        drop(owner);
        let _ = memory.grow(1);
        assert_eq!(indices.to_vec(), vec![0, 2]);
    }
}
