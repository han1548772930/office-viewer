use crate::{ComputeError, PivotAggregateBatch, PivotAggregateParams, PivotAggregateTable};
use js_sys::{Float64Array, Uint8Array, Uint32Array};
use office_wasm_bridge::{self as bridge, BoundaryCopyStats, BridgeError, TaskControl, TaskKind};
use serde::{Deserialize, Serialize};
use wasm_bindgen::prelude::*;
fn js_error(error: ComputeError) -> JsValue {
    bridge::error_to_js(BridgeError::new(error.code, error.message))
}
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Control {
    context: TaskControl,
    params: PivotAggregateParams,
}
#[wasm_bindgen]
pub struct TypedPivotAggregateTable {
    inner: PivotAggregateTable,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}
#[wasm_bindgen]
pub fn create_pivot_aggregate_table(
    values: Float64Array,
    states: Uint8Array,
    labels: Uint32Array,
    control: JsValue,
) -> Result<TypedPivotAggregateTable, JsValue> {
    for buffer in [values.buffer(), states.buffer(), labels.buffer()] {
        bridge::reject_linear_memory_input(&buffer)?;
    }
    let control: Control = bridge::from_control(control)?;
    control
        .context
        .validate(TaskKind::PivotReport)
        .map_err(bridge::error_to_js)?;
    control
        .context
        .budget
        .check_input(control.params.input_bytes().map_err(js_error)?)
        .map_err(bridge::error_to_js)?;
    control
        .context
        .budget
        .check_working(control.params.working_bytes().map_err(js_error)?)
        .map_err(bridge::error_to_js)?;
    if values.length() as usize != control.params.row_count * control.params.value_columns
        || states.length() != values.length()
        || labels.length() as usize != control.params.row_count * control.params.dimension_count
    {
        return Err(js_error(ComputeError::invalid(
            "Pivot input lengths do not match their declared shape",
        )));
    }
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    let maximum = control.context.budget.max_input_bytes;
    let values = bridge::copy_numbers_in(&values, maximum, &mut transfer)?;
    let states = bridge::copy_bytes_in(&states, maximum, &mut transfer)?;
    let labels = bridge::copy_indices_in(&labels, maximum, &mut transfer)?;
    let inner = PivotAggregateTable::new(
        values,
        states,
        labels,
        control.params,
        control.context.budget.max_working_bytes as usize,
    )
    .map_err(js_error)?;
    Ok(TypedPivotAggregateTable {
        inner,
        context: control.context,
        transfer,
    })
}
#[wasm_bindgen]
impl TypedPivotAggregateTable {
    pub fn set_selection(&mut self, selection: Uint8Array) -> Result<(), JsValue> {
        bridge::reject_linear_memory_input(&selection.buffer())?;
        if selection.length() as usize != self.inner.row_count() {
            return Err(js_error(ComputeError::invalid(
                "Pivot selection length does not match its retained source",
            )));
        }
        self.context
            .budget
            .check_working(self.inner.working_bytes().map_err(js_error)?)
            .map_err(bridge::error_to_js)?;
        self.inner
            .set_selection(bridge::copy_bytes_in(
                &selection,
                self.context.budget.max_input_bytes,
                &mut self.transfer,
            )?)
            .map_err(js_error)
    }
    #[allow(clippy::too_many_arguments)]
    pub fn aggregate_batch(
        &mut self,
        columns: Uint32Array,
        operations: Uint8Array,
        job_offsets: Uint32Array,
        dimensions: Uint32Array,
        item_offsets: Uint32Array,
        items: Uint32Array,
    ) -> Result<TypedPivotAggregateBatch, JsValue> {
        for buffer in [
            columns.buffer(),
            operations.buffer(),
            job_offsets.buffer(),
            dimensions.buffer(),
            item_offsets.buffer(),
            items.buffer(),
        ] {
            bridge::reject_linear_memory_input(&buffer)?;
        }
        let maximum = self.context.budget.max_input_bytes;
        let jobs = columns.length() as usize;
        if jobs > 512
            || operations.length() as usize != jobs
            || job_offsets.length() as usize != jobs + 1
            || dimensions.length() as usize > jobs * 256
            || item_offsets.length() as usize != dimensions.length() as usize + 1
        {
            return Err(js_error(ComputeError::invalid(
                "Pivot batch lengths exceed their bounded query shape",
            )));
        }
        let lengths = [
            columns.length(),
            job_offsets.length(),
            dimensions.length(),
            item_offsets.length(),
            items.length(),
        ];
        let bytes = lengths
            .into_iter()
            .try_fold(operations.length() as usize, |bytes, count| {
                (count as usize)
                    .checked_mul(4)
                    .and_then(|part| bytes.checked_add(part))
            })
            .ok_or_else(|| js_error(ComputeError::memory()))?;
        self.context
            .budget
            .check_input(bytes)
            .map_err(bridge::error_to_js)?;
        self.context
            .budget
            .check_output(jobs * 9)
            .map_err(bridge::error_to_js)?;
        // Keep the six caller buffers and their retained WASM copies live with
        // the table, query scratch and both independent output arrays.
        let working = self
            .inner
            .working_bytes()
            .map_err(js_error)?
            .checked_add(
                bytes
                    .checked_mul(2)
                    .ok_or_else(|| js_error(ComputeError::memory()))?,
            )
            .and_then(|value| {
                (items.length() as usize)
                    .checked_mul(16)
                    .and_then(|scratch| value.checked_add(scratch))
            })
            .and_then(|value| value.checked_add(jobs * 18))
            .ok_or_else(|| js_error(ComputeError::memory()))?;
        self.context
            .budget
            .check_working(working)
            .map_err(bridge::error_to_js)?;
        let columns = bridge::copy_indices_in(&columns, maximum, &mut self.transfer)?;
        let operations = bridge::copy_bytes_in(&operations, maximum, &mut self.transfer)?;
        let job_offsets = bridge::copy_indices_in(&job_offsets, maximum, &mut self.transfer)?;
        let dimensions = bridge::copy_indices_in(&dimensions, maximum, &mut self.transfer)?;
        let item_offsets = bridge::copy_indices_in(&item_offsets, maximum, &mut self.transfer)?;
        let items = bridge::copy_indices_in(&items, maximum, &mut self.transfer)?;
        let result = self
            .inner
            .aggregate_batch(
                &columns,
                &operations,
                &job_offsets,
                &dimensions,
                &item_offsets,
                &items,
            )
            .map_err(js_error)?;
        self.context
            .budget
            .check_output(result.values.len() * 9)
            .map_err(bridge::error_to_js)?;
        Ok(TypedPivotAggregateBatch {
            result,
            context: self.context.clone(),
            transfer: BoundaryCopyStats::default(),
        })
    }
    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        self.transfer.control_dto_conversions += 1;
        bridge::to_control(&serde_json::json!({"context":self.context,"transfer":self.transfer}))
    }
}

#[cfg(test)]
#[path = "pivot_wasm_tests.rs"]
mod tests;
#[wasm_bindgen]
pub struct TypedPivotAggregateBatch {
    result: PivotAggregateBatch,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}
#[wasm_bindgen]
impl TypedPivotAggregateBatch {
    // The bridge allocates independent destinations before acquiring a
    // synchronous memory lease. No memory view survives await/grow/free.
    pub fn copy_values(&mut self) -> Result<Float64Array, JsValue> {
        bridge::copy_numbers_out(&self.result.values, &mut self.transfer)
    }
    pub fn copy_states(&mut self) -> Result<Uint8Array, JsValue> {
        bridge::copy_bytes_out(&self.result.states, &mut self.transfer)
    }
    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'a> {
            context: &'a TaskControl,
            length: usize,
            visited_rows: u64,
            transfer: &'a BoundaryCopyStats,
        }
        self.transfer.control_dto_conversions += 1;
        bridge::to_control(&Metadata {
            context: &self.context,
            length: self.result.values.len(),
            visited_rows: self.result.visited_rows,
            transfer: &self.transfer,
        })
    }
}
