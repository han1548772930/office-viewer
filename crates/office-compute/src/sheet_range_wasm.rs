use crate::{ComputeError, SheetRangeCursor, SheetRangeParams};
use js_sys::Uint32Array;
use office_wasm_bridge::{BoundaryCopyStats, BridgeError, TaskControl, TaskKind, copy_indices_in, copy_indices_out,
    error_to_js, from_control, reject_linear_memory_input, to_control};
use serde::{Deserialize, Serialize};
use wasm_bindgen::prelude::*;

fn js_error(error: ComputeError) -> JsValue { error_to_js(BridgeError::new(error.code, error.message)) }
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct SheetRangeControl { context: TaskControl, params: SheetRangeParams }
#[wasm_bindgen]
pub struct TypedSheetRangeCursor { inner: SheetRangeCursor, context: TaskControl, transfer: BoundaryCopyStats }
#[wasm_bindgen]
pub fn create_sheet_range_cursor(rows: Uint32Array, columns: Uint32Array, control: JsValue) -> Result<TypedSheetRangeCursor, JsValue> {
    reject_linear_memory_input(&rows.buffer())?; reject_linear_memory_input(&columns.buffer())?;
    let control: SheetRangeControl = from_control(control)?;
    control.context.validate(TaskKind::SheetRange).map_err(error_to_js)?;
    control.context.budget.check_input((rows.length() as usize + columns.length() as usize) * 4).map_err(error_to_js)?;
    let mut transfer = BoundaryCopyStats { control_dto_conversions: 1, ..Default::default() };
    let rows = copy_indices_in(&rows, control.context.budget.max_input_bytes, &mut transfer)?;
    let columns = copy_indices_in(&columns, control.context.budget.max_input_bytes, &mut transfer)?;
    let inner = SheetRangeCursor::new(rows, columns, control.params, control.context.budget.max_working_bytes as usize).map_err(js_error)?;
    Ok(TypedSheetRangeCursor { inner, context: control.context, transfer })
}
#[wasm_bindgen]
impl TypedSheetRangeCursor {
    pub fn next_batch(&mut self, cells: u32) -> Result<Uint32Array, JsValue> {
        let positions = self.inner.next_batch(cells as usize).map_err(js_error)?;
        self.context.budget.check_output(positions.len() * 4).map_err(error_to_js)?;
        // Only the current batch is copied from a synchronous lease, then freed.
        // The linear-memory buffer is never transferred and no view spans await.
        copy_indices_out(&positions, &mut self.transfer)
    }
    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'a> { context: &'a TaskControl, processed: usize, total: usize, transfer: &'a BoundaryCopyStats }
        self.transfer.control_dto_conversions += 1;
        to_control(&Metadata { context: &self.context, processed: self.inner.processed(), total: self.inner.total(), transfer: &self.transfer })
    }
}

#[cfg(test)]
mod browser_tests {
    use super::*;
    use wasm_bindgen_test::*;
    wasm_bindgen_test_configure!(run_in_browser);
    fn control() -> JsValue {
        let context = TaskControl { protocol_version: office_wasm_bridge::CONTROL_VERSION, request_id: "sheet-range-lease".into(),
            unit_id: "workbook".into(), base_revision: 3, kind: TaskKind::SheetRange, budget: Default::default() };
        let params = SheetRangeParams { row_count: 3, column_count: 1, source_rows: 2, source_columns: 1, direction: crate::SheetRangeDirection::Up, paired: false };
        to_control(&serde_json::json!({ "context": context, "params": params })).unwrap()
    }
    #[wasm_bindgen_test]
    fn batch_survives_cursor_release_and_memory_growth() {
        let mut cursor = create_sheet_range_cursor(Uint32Array::from(&[1, 3, 4][..]), Uint32Array::from(&[2][..]), control()).unwrap();
        let batch = cursor.next_batch(2).unwrap();
        let memory: js_sys::WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
        assert!(!js_sys::Object::is(&batch.buffer(), &memory.buffer()));
        drop(cursor); memory.grow(1);
        assert_eq!(batch.get_index(0), 1); assert_eq!(batch.get_index(6) as i32, -3); assert_eq!(batch.get_index(7), 3);
    }
    #[wasm_bindgen_test]
    fn linear_memory_input_is_rejected_before_creating_a_cursor() {
        let memory: js_sys::WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
        assert!(create_sheet_range_cursor(Uint32Array::new(&memory.buffer()), Uint32Array::from(&[2][..]), control()).is_err());
    }
    #[wasm_bindgen_test]
    fn metadata_counts_real_batch_copies_and_preserves_task_identity() {
        let mut cursor = create_sheet_range_cursor(Uint32Array::from(&[1, 3, 4][..]), Uint32Array::from(&[2][..]), control()).unwrap();
        assert_eq!(cursor.next_batch(2).unwrap().length(), 14); assert_eq!(cursor.next_batch(2).unwrap().length(), 7);
        let metadata: serde_json::Value = from_control(cursor.metadata().unwrap()).unwrap();
        assert_eq!(metadata["context"]["kind"], "sheetRange"); assert_eq!(metadata["context"]["baseRevision"], 3);
        assert_eq!(metadata["processed"], 3); assert_eq!(metadata["total"], 3);
        assert_eq!(metadata["transfer"]["inputCopies"], 2); assert_eq!(metadata["transfer"]["outputCopies"], 2);
        assert_eq!(metadata["transfer"]["outputBytes"], 84); assert_eq!(metadata["transfer"]["rustBufferClones"], 0);
    }
}
