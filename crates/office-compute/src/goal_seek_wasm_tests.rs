//! Unrun browser binding/ownership contracts; native tests cover numerical search.
use super::*;
use wasm_bindgen_test::wasm_bindgen_test;

fn control(kind: &str, working: usize) -> JsValue {
    bridge::to_control(&serde_json::json!({
        "context": { "protocolVersion": bridge::CONTROL_VERSION, "requestId": "goal",
          "unitId": "book", "baseRevision": 3, "kind": kind,
          "budget": { "maxInputBytes": 1024, "maxOutputBytes": 1024, "maxWorkingBytes": working } },
        "params": { "initialValue": 2.0, "targetValue": 4.0, "tolerance": 0.0001, "maxIterations": 100 }
    })).expect("valid DTO")
}
fn decoded(value: JsValue) -> serde_json::Value {
    bridge::from_control(value).expect("binding produces structured DTO")
}
#[wasm_bindgen_test]
fn state_and_metadata_preserve_context_without_bulk_or_json_copy() {
    let mut owner = create_goal_seek(control("goalSeek", 4096)).expect("bounded owner");
    assert_eq!(decoded(owner.state().expect("state"))["nextValue"], 2.0);
    let result = decoded(owner.observe(4.0).expect("converged"));
    assert_eq!(result["status"], "converged");
    assert!(
        result["nextValue"].is_null(),
        "completed search has no next input"
    );
    let metadata = decoded(owner.metadata().expect("metadata"));
    assert_eq!(metadata["context"]["baseRevision"], 3);
    assert_eq!(metadata["transfer"]["controlDtoConversions"], 4);
    for key in [
        "inputCopies",
        "inputBytes",
        "outputCopies",
        "outputBytes",
        "jsonConversions",
        "rustBufferClones",
    ] {
        assert_eq!(
            metadata["transfer"][key], 0,
            "scalar owner has no bulk copies"
        );
    }
    assert!(
        owner.observe(4.0).is_err(),
        "consumed owner rejects further observations"
    );
}
#[wasm_bindgen_test]
fn controls_reject_wrong_domain_and_insufficient_owner_budget() {
    assert!(
        create_goal_seek(control("sort", 4096)).is_err(),
        "wrong task cannot create a goal owner"
    );
    assert!(
        create_goal_seek(control("goalSeek", 1)).is_err(),
        "owner is budgeted before allocation"
    );
}
#[wasm_bindgen_test]
fn invalid_trial_retains_the_previous_completed_pair() {
    let mut owner = create_goal_seek(control("goalSeek", 4096)).expect("bounded owner");
    owner.observe(3.0).expect("initial unsatisfied value");
    let state = decoded(owner.observe(f64::NAN).expect("invalid formula value"));
    assert_eq!(state["status"], "invalidValue");
    assert_eq!(state["changingValue"], 2.0);
    assert_eq!(state["currentValue"], 3.0);
    assert_eq!(
        decoded(owner.stop().expect("idempotent stop"))["status"],
        "invalidValue"
    );
}
