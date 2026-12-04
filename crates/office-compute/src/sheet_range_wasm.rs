use crate::{ComputeError, SHEET_RANGE_POSITION_STRIDE, SheetRangeCursor, SheetRangeParams};
use js_sys::Uint32Array;
use office_wasm_bridge::{self as bridge, BoundaryCopyStats, BridgeError, TaskControl, TaskKind};
use serde::{Deserialize, Serialize};
use wasm_bindgen::prelude::*;

fn js_error(error: ComputeError) -> JsValue {
    bridge::error_to_js(BridgeError::new(error.code, error.message))
}
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct SheetRangeControl {
    context: TaskControl,
    params: SheetRangeParams,
}
#[wasm_bindgen]
pub struct TypedSheetRangeCursor {
    inner: SheetRangeCursor,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}
#[wasm_bindgen]
pub fn create_sheet_range_cursor(
    rows: Uint32Array,
    columns: Uint32Array,
    control: JsValue,
) -> Result<TypedSheetRangeCursor, JsValue> {
    bridge::reject_linear_memory_input(&rows.buffer())?;
    bridge::reject_linear_memory_input(&columns.buffer())?;
    let control: SheetRangeControl = bridge::from_control(control)?;
    control
        .context
        .validate(TaskKind::SheetRange)
        .map_err(bridge::error_to_js)?;
    let input_bytes = control.params.input_bytes().map_err(js_error)?;
    if rows.length() as usize != control.params.row_count
        || columns.length() as usize != control.params.column_count
    {
        return Err(js_error(ComputeError::invalid(
            "Sheet range axis lengths do not match the declared shape",
        )));
    }
    control
        .context
        .budget
        .check_input(input_bytes)
        .map_err(bridge::error_to_js)?;
    let batch_bytes = control.params.maximum_batch_bytes().map_err(js_error)?;
    let working = input_bytes
        .checked_mul(2)
        .and_then(|bytes| {
            batch_bytes
                .checked_mul(2)
                .and_then(|batch| bytes.checked_add(batch))
        })
        .ok_or_else(|| js_error(ComputeError::memory()))?;
    control
        .context
        .budget
        .check_working(working)
        .map_err(bridge::error_to_js)?;
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    let rows =
        bridge::copy_indices_in(&rows, control.context.budget.max_input_bytes, &mut transfer)?;
    let columns = bridge::copy_indices_in(
        &columns,
        control.context.budget.max_input_bytes,
        &mut transfer,
    )?;
    let inner = SheetRangeCursor::new(
        rows,
        columns,
        control.params,
        control.context.budget.max_working_bytes as usize,
    )
    .map_err(js_error)?;
    Ok(TypedSheetRangeCursor {
        inner,
        context: control.context,
        transfer,
    })
}
#[wasm_bindgen]
impl TypedSheetRangeCursor {
    pub fn next_batch(&mut self, cells: u32) -> Result<Uint32Array, JsValue> {
        let count = self.inner.batch_cells(cells as usize).map_err(js_error)?;
        let bytes = count * SHEET_RANGE_POSITION_STRIDE * 4;
        self.context
            .budget
            .check_output(bytes)
            .map_err(bridge::error_to_js)?;
        let positions = self.inner.prepare_batch(cells as usize).map_err(js_error)?;
        // Only the current batch is copied from a synchronous lease, then freed.
        // The linear-memory buffer is never transferred and no view spans await.
        let output = bridge::copy_indices_out(&positions, &mut self.transfer)?;
        self.inner.consume_batch(count);
        Ok(output)
    }
    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'a> {
            context: &'a TaskControl,
            processed: usize,
            total: usize,
            transfer: &'a BoundaryCopyStats,
        }
        self.transfer.control_dto_conversions += 1;
        bridge::to_control(&Metadata {
            context: &self.context,
            processed: self.inner.processed(),
            total: self.inner.total(),
            transfer: &self.transfer,
        })
    }
}

#[cfg(test)]
mod browser_tests {
    use super::*;
    use wasm_bindgen_test::*;
    wasm_bindgen_test_configure!(run_in_browser);
    fn control() -> JsValue {
        let context = TaskControl {
            protocol_version: office_wasm_bridge::CONTROL_VERSION,
            request_id: "sheet-range-lease".into(),
            unit_id: "workbook".into(),
            base_revision: 3,
            kind: TaskKind::SheetRange,
            budget: Default::default(),
        };
        let params = SheetRangeParams {
            row_count: 3,
            column_count: 1,
            source_rows: 2,
            source_columns: 1,
            direction: crate::SheetRangeDirection::Up,
            paired: false,
        };
        bridge::to_control(&serde_json::json!({ "context": context, "params": params })).unwrap()
    }
    #[wasm_bindgen_test]
    fn batch_survives_cursor_release_and_memory_growth() {
        let mut cursor = create_sheet_range_cursor(
            Uint32Array::from(&[1, 3, 4][..]),
            Uint32Array::from(&[2][..]),
            control(),
        )
        .unwrap();
        let batch = cursor.next_batch(2).unwrap();
        let memory: js_sys::WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
        assert!(!js_sys::Object::is(&batch.buffer(), &memory.buffer()));
        drop(cursor);
        memory.grow(1);
        assert_eq!(batch.get_index(0), 1);
        assert_eq!(batch.get_index(6) as i32, -3);
        assert_eq!(batch.get_index(7), 3);
    }
    #[wasm_bindgen_test]
    fn linear_memory_input_is_rejected_before_creating_a_cursor() {
        let memory: js_sys::WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
        assert!(
            create_sheet_range_cursor(
                Uint32Array::new(&memory.buffer()),
                Uint32Array::from(&[2][..]),
                control()
            )
            .is_err()
        );
    }
    #[wasm_bindgen_test]
    fn metadata_counts_real_batch_copies_and_preserves_task_identity() {
        let mut cursor = create_sheet_range_cursor(
            Uint32Array::from(&[1, 3, 4][..]),
            Uint32Array::from(&[2][..]),
            control(),
        )
        .unwrap();
        assert_eq!(cursor.next_batch(2).unwrap().length(), 14);
        assert_eq!(cursor.next_batch(2).unwrap().length(), 7);
        let metadata: serde_json::Value = bridge::from_control(cursor.metadata().unwrap()).unwrap();
        assert_eq!(metadata["context"]["kind"], "sheetRange");
        assert_eq!(metadata["context"]["baseRevision"], 3);
        assert_eq!(metadata["processed"], 3);
        assert_eq!(metadata["total"], 3);
        assert_eq!(metadata["transfer"]["inputCopies"], 2);
        assert_eq!(metadata["transfer"]["outputCopies"], 2);
        assert_eq!(metadata["transfer"]["outputBytes"], 84);
        assert_eq!(metadata["transfer"]["rustBufferClones"], 0);
    }

    #[wasm_bindgen_test]
    fn output_budget_failure_preserves_position_and_allows_a_smaller_batch() {
        let mut cursor = create_sheet_range_cursor(
            Uint32Array::from(&[1, 3, 4][..]),
            Uint32Array::from(&[2][..]),
            control(),
        )
        .unwrap();
        cursor.context.budget.max_output_bytes = 28;
        assert!(
            cursor.next_batch(2).is_err(),
            "two records exceed the output allowance"
        );
        assert_eq!(cursor.inner.processed(), 0);
        assert_eq!(cursor.transfer.output_copies, 0);
        let first = cursor.next_batch(1).expect("one complete record fits");
        assert_eq!(first.get_index(0), 1);
        assert_eq!(cursor.inner.processed(), 1);
        assert_eq!(cursor.next_batch(1).unwrap().get_index(0), 3);
        assert_eq!(cursor.next_batch(1).unwrap().get_index(0), 4);
        assert_eq!(cursor.transfer.output_bytes, 84);
    }

    #[wasm_bindgen_test]
    fn malformed_shape_and_working_budget_are_rejected_before_axis_copy() {
        let rows = Uint32Array::from(&[1, 3, 4][..]);
        let columns = Uint32Array::from(&[2][..]);
        let before = office_wasm_bridge::buffer_pool_stats().allocation_requests;
        let mut value: serde_json::Value = bridge::from_control(control()).unwrap();
        value["params"]["rowCount"] = serde_json::json!(2);
        assert!(
            create_sheet_range_cursor(
                rows.clone(),
                columns.clone(),
                bridge::to_control(&value).unwrap()
            )
            .is_err(),
            "shape must be checked before ingress"
        );
        value["params"]["rowCount"] = serde_json::json!(3);
        // Four u32 axis entries and three 7-u32 output records, both in JS/WASM.
        value["context"]["budget"]["maxWorkingBytes"] = serde_json::json!(199);
        assert!(
            create_sheet_range_cursor(
                rows.clone(),
                columns.clone(),
                bridge::to_control(&value).unwrap()
            )
            .is_err(),
            "two live boundary allocations require 200 bytes"
        );
        assert_eq!(
            office_wasm_bridge::buffer_pool_stats().allocation_requests,
            before
        );
        value["context"]["budget"]["maxWorkingBytes"] = serde_json::json!(200);
        let mut cursor =
            create_sheet_range_cursor(rows, columns, bridge::to_control(&value).unwrap())
                .expect("exact known buffer budget");
        assert_eq!(cursor.next_batch(3).unwrap().length(), 21);
    }

    #[wasm_bindgen(inline_js = r#"
export function rejectRangeBatchAllocation(callback) {
    const original = globalThis.Uint32Array;
    try {
        globalThis.Uint32Array = new Proxy(original, {
            construct(target, args) {
                if (args.length === 1 && args[0] === 14) throw new RangeError('range output fixture');
                return Reflect.construct(target, args);
            }
        });
        callback();
    } finally { globalThis.Uint32Array = original; }
}
"#)]
    extern "C" {
        #[wasm_bindgen(catch, js_name = rejectRangeBatchAllocation)]
        fn reject_range_batch_allocation(callback: &js_sys::Function) -> Result<(), JsValue>;
    }

    #[wasm_bindgen_test]
    fn caught_js_allocation_failure_does_not_skip_unpublished_cells() {
        let mut cursor = create_sheet_range_cursor(
            Uint32Array::from(&[1, 3, 4][..]),
            Uint32Array::from(&[2][..]),
            control(),
        )
        .unwrap();
        {
            let mut check = || {
                assert!(
                    cursor.next_batch(2).is_err(),
                    "fixture must reject the actual independent output allocation"
                );
                assert_eq!(cursor.inner.processed(), 0);
                assert_eq!(cursor.transfer.output_copies, 0);
            };
            // This synchronous fixture never retains the callback. If an
            // assertion unwinds, the test exits and its cursor is discarded.
            let callback =
                wasm_bindgen::closure::Closure::<dyn FnMut()>::borrow_mut_assert_unwind_safe(
                    &mut check,
                );
            reject_range_batch_allocation(callback.as_ref().unchecked_ref())
                .expect("output failure returns through Result");
        }
        let batch = cursor
            .next_batch(2)
            .expect("retry after restoring the allocation API");
        assert_eq!((batch.get_index(0), batch.get_index(7)), (1, 3));
        assert_eq!(cursor.inner.processed(), 2);
        assert_eq!(cursor.transfer.output_copies, 1);
    }
}
