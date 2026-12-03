//! Real managed owners across kernel steps, rejection, cancellation and result handoff.

use office_compute::{
    FormulaNumeric, FormulaNumericOperation, FormulaNumericParams, NumericFilter, StableNumericSort,
};
use office_wasm_bridge::{
    BufferPoolLimits, RetainedBuffer, buffer_pool_stats, set_buffer_pool_limits, trim_buffer_pool,
};

fn reset_pool() {
    assert_eq!(
        trim_buffer_pool().live_bytes,
        0,
        "previous owners must have been released"
    );
    let limits = BufferPoolLimits::new(16 * 1024 * 1024, 1024 * 1024, 1024 * 1024)
        .expect("valid bounded test pool");
    set_buffer_pool_limits(limits).expect("no live allocation blocks the test limits");
}

fn numbers(values: &[f64]) -> RetainedBuffer<f64> {
    let mut owner = RetainedBuffer::try_zeroed(values.len(), values.len() * 8)
        .expect("exact managed numeric capacity");
    owner.copy_from_slice(values);
    owner
}

fn states(values: &[u8]) -> RetainedBuffer<u8> {
    let mut owner = RetainedBuffer::try_zeroed(values.len(), values.len())
        .expect("exact managed state capacity");
    owner.copy_from_slice(values);
    owner
}

fn numeric_params(operation: FormulaNumericOperation, rows: usize) -> FormulaNumericParams {
    FormulaNumericParams {
        operation,
        rows,
        columns: 0,
        right_columns: 0,
        constant: false,
    }
}

#[test]
fn formula_sort_moves_managed_and_native_workspaces_without_copying_input_storage() {
    reset_pool();
    for input in [
        vec![4.0],
        vec![3.0, -1.0, 3.0],
        vec![7.0, 2.0, -4.0, 2.0, 5.0],
        vec![8.0, 3.0, 6.0, 1.0, 5.0, 2.0, 7.0, 4.0],
    ] {
        let before = buffer_pool_stats();
        let owner = numbers(&input);
        let params = numeric_params(FormulaNumericOperation::Sort, input.len());
        let mut task = FormulaNumeric::new(owner, Vec::new(), params, 16 * 1024 * 1024)
            .expect("bounded managed formula sort");
        assert_eq!(buffer_pool_stats().live_bytes, input.len() * 8);
        assert_eq!(
            buffer_pool_stats().allocation_requests - before.allocation_requests,
            1
        );
        while !task.step(1).expect("bounded sort step") {}
        let result = task.take_result().expect("complete result ownership");
        let mut expected = input;
        expected.sort_by(f64::total_cmp);
        assert_eq!(
            result.values, expected,
            "all merge passes retain the full result"
        );
        assert_eq!(result.status, 0);
        assert!(
            task.take_result().is_err(),
            "result ownership cannot be consumed twice"
        );
        drop(task);
        assert_eq!(
            buffer_pool_stats().live_bytes,
            0,
            "handoff or Drop releases each owner"
        );
        assert_eq!(
            buffer_pool_stats().allocation_requests - before.allocation_requests,
            1
        );
        drop(result);
        trim_buffer_pool();
    }
}

#[test]
fn cancelled_managed_matrix_job_returns_both_inputs_and_reused_job_keeps_full_result() {
    reset_pool();
    let params = FormulaNumericParams {
        operation: FormulaNumericOperation::Multiply,
        rows: 2,
        columns: 3,
        right_columns: 2,
        constant: false,
    };
    let create = || {
        FormulaNumeric::new(
            numbers(&[1.0, 2.0, 3.0, 4.0, 5.0, 6.0]),
            numbers(&[7.0, 8.0, 9.0, 10.0, 11.0, 12.0]),
            params.clone(),
            16 * 1024 * 1024,
        )
        .expect("valid rectangular managed matrix job")
    };
    let mut cancelled = create();
    assert_eq!(buffer_pool_stats().live_bytes, 96);
    assert!(
        !cancelled.step(1).expect("one scalar operation"),
        "one step is incomplete"
    );
    assert!(
        cancelled.take_result().is_err(),
        "partial multiplication is never published"
    );
    drop(cancelled);
    assert_eq!(
        buffer_pool_stats().live_bytes,
        0,
        "cancelled owner is released by Drop"
    );
    let hits = buffer_pool_stats().cache_hits;
    let mut task = create();
    assert_eq!(
        buffer_pool_stats().cache_hits - hits,
        2,
        "both exact input blocks are reused"
    );
    while !task.step(1).expect("bounded multiplication") {}
    let result = task
        .take_result()
        .expect("complete rectangular multiplication");
    assert_eq!(result.values, vec![58.0, 64.0, 139.0, 154.0]);
    drop(task);
    assert_eq!(trim_buffer_pool().live_bytes, 0);
}

#[test]
fn constructor_rejection_releases_managed_inputs_without_publishing_partial_results() {
    reset_pool();
    let error = FormulaNumeric::new(
        numbers(&[1.0, f64::NAN]),
        Vec::new(),
        numeric_params(FormulaNumericOperation::Sort, 2),
        16 * 1024 * 1024,
    )
    .err()
    .expect("non-finite input is rejected");
    assert_eq!(error.code, "COMPUTE_INVALID_INPUT");
    assert_eq!(buffer_pool_stats().live_bytes, 0);
    let error = StableNumericSort::new(numbers(&[1.0]), states(&[2]), 1, vec![0], true)
        .err()
        .expect("uncollated text state is rejected");
    assert_eq!(error.code, "COMPUTE_UNSUPPORTED_TYPE");
    assert_eq!(buffer_pool_stats().live_bytes, 0);
    trim_buffer_pool();
}

#[test]
fn managed_sort_and_filter_keep_stable_null_and_duplicate_semantics_after_cancellation() {
    reset_pool();
    let values = [2.0, 1.0, 2.0, 1.0, 0.0, 2.0, 1.0, 3.0, 4.0, 2.0, 9.0, 4.0];
    let kinds = [1, 1, 1, 1, 0, 1, 1, 1, 1, 1, 1, 1];
    let create = || {
        StableNumericSort::new(numbers(&values), states(&kinds), 6, vec![0, 1], true)
            .expect("valid two-key sort")
    };
    let mut cancelled = create();
    assert!(
        !cancelled.step(1),
        "one write cannot complete the six-row sort"
    );
    assert_eq!(buffer_pool_stats().live_bytes, 108);
    drop(cancelled);
    assert_eq!(buffer_pool_stats().live_bytes, 0);
    let mut sorter = create();
    while !sorter.step(1) {}
    let order = sorter.take_result().expect("complete stable order");
    assert_eq!(
        order,
        vec![1, 3, 2, 5, 0, 4],
        "duplicate rows are stable and nulls remain last"
    );
    drop(sorter);
    let mut filter = NumericFilter::new(
        numbers(&values),
        states(&kinds),
        6,
        vec![5, 5],
        vec![2.0, 4.0],
        vec![0.0, 0.0],
        true,
    )
    .expect("bounded two-predicate filter");
    assert!(
        filter.take_result().is_err(),
        "unprocessed matches are not a result"
    );
    while !filter.step(1) {}
    assert_eq!(
        filter.take_result().expect("complete filtered region"),
        vec![2, 5]
    );
    drop(filter);
    assert_eq!(trim_buffer_pool().live_bytes, 0);
}
