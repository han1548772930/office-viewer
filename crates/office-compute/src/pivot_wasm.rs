use crate::{ComputeError, PivotAggregateParams, PivotAggregateTable, PivotAggregateBatch};
use js_sys::{Float64Array, Uint8Array, Uint32Array};
use office_wasm_bridge::{BoundaryCopyStats, BridgeError, TaskControl, TaskKind, copy_numbers_in, copy_bytes_in,
    copy_indices_in, copy_numbers_out, copy_bytes_out, error_to_js, from_control, reject_linear_memory_input, to_control};
use serde::{Deserialize, Serialize};
use wasm_bindgen::prelude::*;
fn js_error(error: ComputeError) -> JsValue { error_to_js(BridgeError::new(error.code,error.message)) }
#[derive(Deserialize)]
#[serde(rename_all="camelCase",deny_unknown_fields)]
struct Control { context: TaskControl, params: PivotAggregateParams }
#[wasm_bindgen]
pub struct TypedPivotAggregateTable { inner: PivotAggregateTable, context: TaskControl, transfer: BoundaryCopyStats }
#[wasm_bindgen]
pub fn create_pivot_aggregate_table(values: Float64Array, states: Uint8Array, labels: Uint32Array, control: JsValue) -> Result<TypedPivotAggregateTable,JsValue> {
    for buffer in [values.buffer(),states.buffer(),labels.buffer()] { reject_linear_memory_input(&buffer)?; }
    let control: Control = from_control(control)?; control.context.validate(TaskKind::PivotReport).map_err(error_to_js)?;
    control.context.budget.check_input(control.params.input_bytes().map_err(js_error)?).map_err(error_to_js)?;
    control.context.budget.check_working(control.params.working_bytes().map_err(js_error)?).map_err(error_to_js)?;
    let mut transfer = BoundaryCopyStats { control_dto_conversions:1,..Default::default() };
    let maximum = control.context.budget.max_input_bytes;
    let values = copy_numbers_in(&values,maximum,&mut transfer)?;
    let states = copy_bytes_in(&states,maximum,&mut transfer)?;
    let labels = copy_indices_in(&labels,maximum,&mut transfer)?;
    let inner = PivotAggregateTable::new(values,states,labels,control.params,control.context.budget.max_working_bytes as usize).map_err(js_error)?;
    Ok(TypedPivotAggregateTable { inner,context:control.context,transfer })
}
#[wasm_bindgen]
impl TypedPivotAggregateTable {
    pub fn set_selection(&mut self,selection: Uint8Array) -> Result<(),JsValue> {
        reject_linear_memory_input(&selection.buffer())?;
        self.inner.set_selection(copy_bytes_in(&selection,self.context.budget.max_input_bytes,&mut self.transfer)?).map_err(js_error)
    }
    #[allow(clippy::too_many_arguments)]
    pub fn aggregate_batch(&mut self,columns: Uint32Array,operations: Uint8Array,job_offsets: Uint32Array,dimensions: Uint32Array,
        item_offsets: Uint32Array,items: Uint32Array) -> Result<TypedPivotAggregateBatch,JsValue> {
        for buffer in [columns.buffer(),operations.buffer(),job_offsets.buffer(),dimensions.buffer(),item_offsets.buffer(),items.buffer()] { reject_linear_memory_input(&buffer)?; }
        let maximum = self.context.budget.max_input_bytes;
        let bytes = (columns.length() as usize + job_offsets.length() as usize + dimensions.length() as usize + item_offsets.length() as usize + items.length() as usize) * 4 + operations.length() as usize;
        self.context.budget.check_input(bytes).map_err(error_to_js)?;
        let columns = copy_indices_in(&columns,maximum,&mut self.transfer)?;
        let operations = copy_bytes_in(&operations,maximum,&mut self.transfer)?;
        let job_offsets = copy_indices_in(&job_offsets,maximum,&mut self.transfer)?;
        let dimensions = copy_indices_in(&dimensions,maximum,&mut self.transfer)?;
        let item_offsets = copy_indices_in(&item_offsets,maximum,&mut self.transfer)?;
        let items = copy_indices_in(&items,maximum,&mut self.transfer)?;
        let result = self.inner.aggregate_batch(&columns,&operations,&job_offsets,&dimensions,&item_offsets,&items).map_err(js_error)?;
        self.context.budget.check_output(result.values.len()*9).map_err(error_to_js)?;
        Ok(TypedPivotAggregateBatch { result,context:self.context.clone(),transfer:BoundaryCopyStats::default() })
    }
    pub fn metadata(&mut self) -> Result<JsValue,JsValue> {
        self.transfer.control_dto_conversions += 1;
        to_control(&serde_json::json!({"context":self.context,"transfer":self.transfer}))
    }
}
#[wasm_bindgen]
pub struct TypedPivotAggregateBatch { result: PivotAggregateBatch,context:TaskControl,transfer:BoundaryCopyStats }
#[wasm_bindgen]
impl TypedPivotAggregateBatch {
    // The bridge allocates independent destinations before acquiring a
    // synchronous memory lease. No memory view survives await/grow/free.
    pub fn copy_values(&mut self) -> Result<Float64Array,JsValue> { copy_numbers_out(&self.result.values,&mut self.transfer) }
    pub fn copy_states(&mut self) -> Result<Uint8Array,JsValue> { copy_bytes_out(&self.result.states,&mut self.transfer) }
    pub fn metadata(&mut self) -> Result<JsValue,JsValue> {
        #[derive(Serialize)] #[serde(rename_all="camelCase")]
        struct Metadata<'a> { context:&'a TaskControl,length:usize,visited_rows:u64,transfer:&'a BoundaryCopyStats }
        self.transfer.control_dto_conversions += 1;
        to_control(&Metadata {context:&self.context,length:self.result.values.len(),visited_rows:self.result.visited_rows,transfer:&self.transfer})
    }
}
