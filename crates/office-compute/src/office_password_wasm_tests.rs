//! Deferred browser binding contracts for typed control, copies and ownership.
use js_sys::Uint8Array;
use wasm_bindgen::JsValue;
use wasm_bindgen_test::wasm_bindgen_test;

use crate::office_password_wasm;

fn control(kind: &str, working: usize) -> JsValue {
    office_wasm_bridge::to_control(&serde_json::json!({
        "context":{"protocolVersion":2,"requestId":"password","unitId":"book","baseRevision":3,"kind":kind,
            "budget":{"maxInputBytes":1024,"maxOutputBytes":1024,"maxWorkingBytes":working}},
        "params":{"algorithm":"SHA-256","spinCount":300,"passwordBytes":2,"saltBytes":2}
    })).expect("control DTO")
}

#[wasm_bindgen_test]
async fn input_is_owned_and_output_is_independent_across_macro_task_yields() {
    let input = Uint8Array::from(&[1_u8, 2, 65, 0][..]);
    let mut owner = office_password_wasm::create_office_password(
        input.clone(),
        control("officePassword", 65536),
    )
    .expect("owner");
    input.fill(0, 0, 4);
    assert!(
        owner.finish().is_err(),
        "unfinished task cannot publish a digest"
    );
    assert!(
        !owner.step(256).expect("first step"),
        "first slice leaves cancellable work"
    );
    crate::wasm_api::compute_yield()
        .await
        .expect("Worker macro-task yield");
    assert!(owner.step(256).expect("last step"), "all work completed");
    let mut output = owner.finish().expect("result");
    assert!(owner.step(1).is_err(), "consumed owner rejects reentry");
    let hash = output.copy_hash().expect("independent copy");
    let metadata: serde_json::Value =
        office_wasm_bridge::from_control(output.metadata().expect("metadata"))
            .expect("typed metadata");
    assert_eq!(metadata["context"]["baseRevision"], 3);
    assert_eq!(metadata["transfer"]["inputBytes"], 4);
    assert_eq!(metadata["transfer"]["outputBytes"], 32);
    assert_eq!(metadata["transfer"]["inputCopies"], 1);
    assert_eq!(metadata["transfer"]["outputCopies"], 1);
    drop(output);
    let bytes = hash.to_vec();
    let actual: String = bytes.iter().map(|byte| format!("{byte:02x}")).collect();
    assert_eq!(
        actual,
        "5dccb866555af3c05dc1935254afac9e85d4f338bd967fe08ee23272a7dac5aa"
    );
}

#[wasm_bindgen_test]
fn wrong_domain_and_insufficient_memory_are_rejected() {
    for (kind, budget) in [("sort", 65536), ("officePassword", 1)] {
        assert!(
            office_password_wasm::create_office_password(
                Uint8Array::from(&[1_u8, 2, 65, 0][..]),
                control(kind, budget)
            )
            .is_err(),
            "domain and budget are checked before allocation"
        );
    }
}
