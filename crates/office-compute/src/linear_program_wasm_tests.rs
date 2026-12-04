use super::create_linear_program;
use js_sys::{Float64Array, Object, WebAssembly};
use office_wasm_bridge::{self as bridge, TaskControl, TaskKind};
use wasm_bindgen::JsCast;
use wasm_bindgen_test::{wasm_bindgen_test, wasm_bindgen_test_configure};
wasm_bindgen_test_configure!(run_in_browser);

#[wasm_bindgen_test]
fn output_owns_only_solution_and_survives_release() {
    let context = TaskControl { protocol_version: bridge::CONTROL_VERSION, request_id: "solver".into(),
        unit_id: "book".into(), base_revision: 1, kind: TaskKind::Solver, budget: Default::default() };
    let control = bridge::to_control(&serde_json::json!({ "context": context, "params": {
        "variables": 1, "constraints": 1, "nonNegative": true, "maximize": true,
        "precision": 0.000001, "automaticScaling": false } })).expect("control");
    let mut owner = create_linear_program(Float64Array::from(&[1.,0.,1.,4.][..]), control).expect("owner");
    assert!(owner.copy_solution().is_err(), "unstarted model has no completed basis");
    loop {
        let state: serde_json::Value = bridge::from_control(owner.step(1).expect("step")).expect("state");
        if state["status"] != "running" { assert_eq!(state["status"], "optimal"); break; }
    }
    let values = owner.copy_solution().expect("solution");
    let metadata: serde_json::Value = bridge::from_control(owner.metadata().expect("metadata")).expect("metadata DTO");
    assert_eq!(metadata["transfer"]["inputBytes"], 32);
    assert_eq!(metadata["transfer"]["outputBytes"], 8);
    let memory: WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
    assert!(!Object::is(&values.buffer(), &memory.buffer()), "never expose transferable linear memory");
    drop(owner); let _ = memory.grow(1);
    assert_eq!(values.to_vec(), vec![4.]);
}
