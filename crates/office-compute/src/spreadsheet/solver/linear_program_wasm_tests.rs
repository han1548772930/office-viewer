use super::create_linear_program;
use js_sys::{Float64Array, Object, Reflect, SharedArrayBuffer, WebAssembly};
use office_wasm_bridge::{self as bridge, TaskControl, TaskKind};
use wasm_bindgen::JsCast;
use wasm_bindgen::JsValue;
use wasm_bindgen_test::{wasm_bindgen_test, wasm_bindgen_test_configure};
wasm_bindgen_test_configure!(run_in_browser);

#[wasm_bindgen_test]
fn output_owns_only_solution_and_survives_release() {
    let context = TaskControl {
        protocol_version: bridge::CONTROL_VERSION,
        request_id: "solver".into(),
        unit_id: "book".into(),
        base_revision: 1,
        kind: TaskKind::Solver,
        budget: Default::default(),
    };
    let control = bridge::to_control(&serde_json::json!({ "context": context, "params": {
        "variables": 1, "constraints": 1, "nonNegative": true, "maximize": true,
        "precision": 0.000001, "automaticScaling": false } }))
    .expect("control");
    let mut owner =
        create_linear_program(Float64Array::from(&[1., 0., 1., 4.][..]), control).expect("owner");
    assert!(
        owner.copy_solution().is_err(),
        "unstarted model has no completed basis"
    );
    loop {
        let state: serde_json::Value =
            bridge::from_control(owner.step(1).expect("step")).expect("state");
        if state["status"] != "running" {
            assert_eq!(state["status"], "optimal");
            break;
        }
    }
    let values = owner.copy_solution().expect("solution");
    let metadata: serde_json::Value =
        bridge::from_control(owner.metadata().expect("metadata")).expect("metadata DTO");
    assert_eq!(metadata["transfer"]["inputBytes"], 32);
    assert_eq!(metadata["transfer"]["outputBytes"], 8);
    let memory: WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
    assert!(
        !Object::is(&values.buffer(), &memory.buffer()),
        "never expose transferable linear memory"
    );
    drop(owner);
    let _ = memory.grow(1);
    assert_eq!(values.to_vec(), vec![4.]);
}

#[wasm_bindgen_test]
fn control_shape_and_all_boundary_budgets_reject_before_copy() {
    let context = TaskControl {
        protocol_version: bridge::CONTROL_VERSION,
        request_id: "solver-budget".into(),
        unit_id: "book".into(),
        base_revision: 1,
        kind: TaskKind::Solver,
        budget: Default::default(),
    };
    let control = |context: TaskControl| {
        bridge::to_control(&serde_json::json!({ "context": context, "params": {
        "variables": 1, "constraints": 1, "nonNegative": true, "maximize": true,
        "precision": 0.000001, "automaticScaling": false } }))
        .expect("valid control DTO")
    };
    let input = Float64Array::from(&[1., 0., 1., 4.][..]);
    let mut wrong_kind = context.clone();
    wrong_kind.kind = TaskKind::GoalSeek;
    assert!(
        create_linear_program(input.clone(), control(wrong_kind)).is_err(),
        "wrong task domain is rejected"
    );
    for boundary in 0..3 {
        let mut limited = context.clone();
        match boundary {
            0 => limited.budget.max_input_bytes = 31,
            1 => limited.budget.max_output_bytes = 7,
            _ => limited.budget.max_working_bytes = 1,
        }
        assert!(
            create_linear_program(input.clone(), control(limited)).is_err(),
            "all three boundaries are preflighted"
        );
    }
    assert!(
        create_linear_program(Float64Array::from(&[1., 0.][..]), control(context)).is_err(),
        "actual view shape is required"
    );
}

#[wasm_bindgen_test]
fn aliased_and_shared_inputs_reject_and_failed_output_preserves_owner() {
    let context = TaskControl {
        protocol_version: bridge::CONTROL_VERSION,
        request_id: "solver-owner".into(),
        unit_id: "book".into(),
        base_revision: 1,
        kind: TaskKind::Solver,
        budget: Default::default(),
    };
    let control = || {
        bridge::to_control(&serde_json::json!({ "context": context, "params": {
            "variables": 1, "constraints": 1, "nonNegative": true, "maximize": true,
            "precision": 0.000001, "automaticScaling": false } }))
        .expect("control DTO")
    };
    let memory: WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
    let alias = Float64Array::new_with_byte_offset_and_length(&memory.buffer(), 0, 4);
    assert!(
        create_linear_program(alias, control()).is_err(),
        "the retained constructor cannot borrow a caller view of linear memory"
    );
    let shared_constructor =
        Reflect::get(&js_sys::global(), &JsValue::from_str("SharedArrayBuffer"))
            .expect("global constructor lookup");
    if shared_constructor.is_function() {
        let shared = Float64Array::new(SharedArrayBuffer::new(32).as_ref());
        assert!(
            create_linear_program(shared, control()).is_err(),
            "a concurrently writable buffer is not an immutable solver snapshot"
        );
    } else {
        wasm_bindgen_test::console_log!(
            "NOT COVERED: SharedArrayBuffer unavailable; rerun with COOP/COEP"
        );
    }
    let mut owner =
        create_linear_program(Float64Array::from(&[1., 0., 1., 4.][..]), control()).expect("owner");
    while owner.inner.state().status == crate::linear_program::LinearProgramStatus::Running {
        owner.step(32).expect("step");
    }
    owner.context.budget.max_output_bytes = 7;
    assert!(
        owner.copy_solution().is_err(),
        "output preflight rejects before copying"
    );
    assert_eq!(owner.transfer.output_copies, 0);
    owner.context.budget.max_output_bytes = 8;
    let _ = memory.grow(1);
    let retry = owner
        .copy_solution()
        .expect("retry retains the completed basis");
    assert_eq!(retry.to_vec(), vec![4.]);
    assert_eq!(owner.transfer.output_copies, 1);
    assert_eq!(owner.transfer.output_bytes, 8);
    drop(owner);
    assert_eq!(
        retry.to_vec(),
        vec![4.],
        "independent output outlives its owner"
    );
}
