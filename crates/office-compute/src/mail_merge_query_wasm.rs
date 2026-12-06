//! Protocol-2 boundary for retained file-query inputs and independent row indices.

use crate::ComputeError;
use crate::mail_merge_query::MailMergeQuery;
use crate::mail_merge_query_plan::MailMergeQueryParams;
use js_sys::{Float64Array, Uint8Array, Uint32Array};
use office_wasm_bridge::{self, BoundaryCopyStats, BridgeError, TaskControl, TaskKind};
use serde::{Deserialize, Serialize};
use wasm_bindgen::JsValue;
use wasm_bindgen::prelude::wasm_bindgen;

fn js_error(error: ComputeError) -> JsValue {
    office_wasm_bridge::error_to_js(BridgeError::new(error.code, error.message))
}
fn consumed() -> JsValue {
    js_error(ComputeError::new(
        "COMPUTE_RESULT_CONSUMED",
        "Mail merge query was consumed or failed",
    ))
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct QueryControl {
    context: TaskControl,
    params: MailMergeQueryParams,
}

/// Unique owner of a budgeted query; free releases all retained input buffers.
#[wasm_bindgen]
pub struct TypedMailMergeQuery {
    inner: Option<MailMergeQuery>,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}

/// Check admission before copying six ordinary typed arrays into retained memory.
#[wasm_bindgen]
#[allow(clippy::too_many_arguments)]
pub fn create_mail_merge_query(
    numbers: Float64Array,
    states: Uint8Array,
    text_ids: Uint32Array,
    offsets: Uint32Array,
    characters: Uint32Array,
    ranks: Uint32Array,
    control: JsValue,
) -> Result<TypedMailMergeQuery, JsValue> {
    for buffer in [
        numbers.buffer(),
        states.buffer(),
        text_ids.buffer(),
        offsets.buffer(),
        characters.buffer(),
        ranks.buffer(),
    ] {
        office_wasm_bridge::reject_linear_memory_input(&buffer)?;
    }
    let control: QueryControl = office_wasm_bridge::from_control(control)?;
    control
        .context
        .validate(TaskKind::Filter)
        .map_err(office_wasm_bridge::error_to_js)?;
    let memory = control.params.memory_estimate().map_err(js_error)?;
    let length = control.params.value_count();
    if numbers.length() as usize != length
        || states.length() as usize != length
        || text_ids.length() as usize != length
        || offsets.length() != control.params.dictionary_count + 1
        || ranks.length() != control.params.dictionary_count
        || characters.length() != control.params.character_count
    {
        return Err(js_error(ComputeError::invalid(
            "Mail merge query input shape is invalid",
        )));
    }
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
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    let maximum = control.context.budget.max_input_bytes;
    let numbers = office_wasm_bridge::copy_numbers_in(&numbers, maximum, &mut transfer)?;
    let states = office_wasm_bridge::copy_bytes_in(&states, maximum, &mut transfer)?;
    let text_ids = office_wasm_bridge::copy_indices_in(&text_ids, maximum, &mut transfer)?;
    let offsets = office_wasm_bridge::copy_indices_in(&offsets, maximum, &mut transfer)?;
    let characters = office_wasm_bridge::copy_indices_in(&characters, maximum, &mut transfer)?;
    let ranks = office_wasm_bridge::copy_indices_in(&ranks, maximum, &mut transfer)?;
    let inner = MailMergeQuery::new(
        numbers,
        states,
        text_ids,
        offsets,
        characters,
        ranks,
        control.params,
        control.context.budget.max_working_bytes as usize,
    )
    .map_err(js_error)?;
    Ok(TypedMailMergeQuery {
        inner: Some(inner),
        context: control.context,
        transfer,
    })
}

#[wasm_bindgen]
impl TypedMailMergeQuery {
    /// A failed step destroys the retained input owner immediately.
    pub fn step(&mut self, budget: u32) -> Result<bool, JsValue> {
        match self.inner.as_mut().ok_or_else(consumed)?.step(budget) {
            Ok(done) => Ok(done),
            Err(error) => {
                self.inner = None;
                Err(js_error(error))
            }
        }
    }
    /// Returns measured row/merge work, with no timer-derived progress.
    pub fn progress(&self) -> Result<f64, JsValue> {
        Ok(self.inner.as_ref().ok_or_else(consumed)?.progress())
    }
    /// Moves the result and drops dictionaries, plan, and sorting scratch space.
    pub fn finish(&mut self) -> Result<TypedMailMergeQueryResult, JsValue> {
        let indices = self
            .inner
            .as_mut()
            .ok_or_else(consumed)?
            .take_result()
            .map_err(js_error)?;
        self.inner = None;
        Ok(TypedMailMergeQueryResult {
            indices,
            context: self.context.clone(),
            transfer: self.transfer.clone(),
        })
    }
}

/// Completed query rows; the default JS output is an independent buffer.
#[wasm_bindgen]
pub struct TypedMailMergeQueryResult {
    indices: Vec<u32>,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}

#[wasm_bindgen]
impl TypedMailMergeQueryResult {
    /// The bridge leases only after allocating the JS destination, refreshes the
    /// view against current memory, and copies once without await or reentrancy.
    pub fn copy_indices(&mut self) -> Result<Uint32Array, JsValue> {
        self.context
            .budget
            .check_output(self.indices.len() * 4)
            .map_err(office_wasm_bridge::error_to_js)?;
        office_wasm_bridge::copy_indices_out(&self.indices, &mut self.transfer)
    }
    /// Read after copy_indices to include its measured outbound copy.
    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'a> {
            context: &'a TaskControl,
            index_length: usize,
            byte_length: usize,
            transfer: &'a BoundaryCopyStats,
        }
        self.transfer.control_dto_conversions += 1;
        office_wasm_bridge::to_control(&Metadata {
            context: &self.context,
            index_length: self.indices.len(),
            byte_length: self.indices.len() * 4,
            transfer: &self.transfer,
        })
    }
}
