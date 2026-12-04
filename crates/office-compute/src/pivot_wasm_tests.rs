//! Browser contract drafts; execution is deferred to unified validation.
use super::*;
use wasm_bindgen_test::wasm_bindgen_test;

fn control() -> JsValue {
    bridge::to_control(&serde_json::json!({
        "context": { "protocolVersion": bridge::CONTROL_VERSION, "requestId": "pivot-ingress",
            "unitId": "book", "baseRevision": 1, "kind": "pivotReport",
            "budget": { "maxInputBytes": 1_000_000, "maxOutputBytes": 1_000_000, "maxWorkingBytes": 16_000_000 } },
        "params": { "rowCount": 3, "valueColumns": 1, "dimensionCount": 1 }
    })).expect("pivot control DTO")
}
fn table() -> TypedPivotAggregateTable {
    create_pivot_aggregate_table(
        Float64Array::from(&[1.0, 2.0, 3.0][..]),
        Uint8Array::from(&[1, 1, 1][..]),
        Uint32Array::from(&[10, 20, 20][..]),
        control(),
    )
    .expect("valid retained pivot table")
}
fn sum(table: &mut TypedPivotAggregateTable) -> Result<TypedPivotAggregateBatch, JsValue> {
    table.aggregate_batch(
        Uint32Array::from(&[0][..]),
        Uint8Array::from(&[0][..]),
        Uint32Array::from(&[0, 0][..]),
        Uint32Array::new_with_length(0),
        Uint32Array::from(&[0][..]),
        Uint32Array::new_with_length(0),
    )
}

#[wasm_bindgen_test]
fn oversized_arrays_cannot_use_small_declared_dimensions_to_allocate_first() {
    let before = bridge::buffer_pool_stats().allocation_requests;
    assert!(
        create_pivot_aggregate_table(
            Float64Array::new_with_length(100),
            Uint8Array::new_with_length(100),
            Uint32Array::from(&[1, 2, 3][..]),
            control()
        )
        .is_err(),
        "actual shape is checked before any managed ingress"
    );
    assert_eq!(bridge::buffer_pool_stats().allocation_requests, before);
}

#[wasm_bindgen_test]
fn malformed_selection_and_query_keep_the_previous_table_and_do_not_copy() {
    let mut table = table();
    table
        .set_selection(Uint8Array::from(&[1, 0, 1][..]))
        .unwrap();
    let before = bridge::buffer_pool_stats().allocation_requests;
    let copies = table.transfer.input_copies;
    assert!(
        table.set_selection(Uint8Array::new_with_length(4)).is_err(),
        "selection requires exactly one byte per row"
    );
    assert!(
        table
            .aggregate_batch(
                Uint32Array::new_with_length(513),
                Uint8Array::new_with_length(513),
                Uint32Array::new_with_length(514),
                Uint32Array::new_with_length(0),
                Uint32Array::from(&[0][..]),
                Uint32Array::new_with_length(0)
            )
            .is_err(),
        "query jobs are bounded before copying"
    );
    assert_eq!(bridge::buffer_pool_stats().allocation_requests, before);
    assert_eq!(table.transfer.input_copies, copies);
    assert_eq!(
        sum(&mut table).unwrap().copy_values().unwrap().get_index(0),
        4.0,
        "invalid selection must not replace the live selection"
    );
}

#[wasm_bindgen_test]
fn query_input_and_output_budgets_fail_before_copy_and_allow_retry() {
    let mut table = table();
    let before = bridge::buffer_pool_stats().allocation_requests;
    let base = table.inner.working_bytes().unwrap();
    // Query is 17 bytes (u32 column, u8 operation, two offsets, one item offset).
    table.context.budget.max_working_bytes = (base + 2 * 17 + 18 - 1) as u32;
    assert!(
        sum(&mut table).is_err(),
        "both six-buffer inputs and output arrays must fit"
    );
    table.context.budget.max_working_bytes += 1;
    table.context.budget.max_output_bytes = 8;
    assert!(
        sum(&mut table).is_err(),
        "numeric value and state require 9 output bytes"
    );
    assert_eq!(bridge::buffer_pool_stats().allocation_requests, before);
    table.context.budget.max_output_bytes = 9;
    let mut result = sum(&mut table).expect("same live table is reusable after rejected preflight");
    assert_eq!(result.copy_values().unwrap().get_index(0), 6.0);
    assert_eq!(result.copy_states().unwrap().get_index(0), 1);
}
