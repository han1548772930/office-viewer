use js_sys::{Uint16Array, WebAssembly};
use office_wasm_bridge::{BoundaryCopyStats, TaskControl, TaskKind};
use wasm_bindgen::JsCast;
use wasm_bindgen_test::{wasm_bindgen_test, wasm_bindgen_test_configure};

use crate::create_document_grammar;

wasm_bindgen_test_configure!(run_in_browser);

fn context() -> TaskControl {
    TaskControl {
        protocol_version: office_wasm_bridge::CONTROL_VERSION,
        request_id: "grammar:1".into(),
        unit_id: "proofing-doc".into(),
        base_revision: 9,
        kind: TaskKind::DocumentGrammar,
        budget: Default::default(),
    }
}

#[wasm_bindgen_test]
fn grammar_dto_survives_owner_release_and_memory_growth_with_real_copy_metrics() {
    let mut grammar = create_document_grammar("en-US").expect("bundled grammar");
    let units: Vec<u16> = "🙂 This is the the example.".encode_utf16().collect();
    let input = Uint16Array::from(units.as_slice());
    let control = office_wasm_bridge::to_control(&serde_json::json!({"context": context()}))
        .expect("typed control");
    let output = grammar
        .check(input.clone(), control)
        .expect("curated diagnostics");
    input.fill(0, 0, input.length());
    let transfer: BoundaryCopyStats =
        office_wasm_bridge::from_control(grammar.transfer_stats().expect("stats"))
            .expect("stats shape");
    assert_eq!(
        transfer.input_copies, 1,
        "authored UTF-16 copied once into Rust"
    );
    assert_eq!(
        transfer.input_bytes,
        units.len() as u64 * 2,
        "copies include actual authored UTF-16 bytes"
    );
    assert_eq!(
        transfer.output_copies, 0,
        "diagnostics are a DTO, not a fabricated binary transfer"
    );
    assert!(
        transfer.control_dto_conversions >= 3,
        "control and result conversions are measured"
    );
    drop(grammar);
    let memory: WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
    memory.grow(1);
    let decoded: serde_json::Value =
        office_wasm_bridge::from_control(output).expect("independent DTO");
    assert_eq!(
        decoded["context"]["baseRevision"], 9,
        "result retains captured revision"
    );
    assert!(
        decoded["result"]["issues"]
            .as_array()
            .expect("issues array")
            .iter()
            .any(|item| item["ruleId"] == "RepeatedWords"),
        "the actual Rust engine produced and retained the diagnostic"
    );
}

#[wasm_bindgen_test]
fn grammar_rejects_wrong_domain_and_small_working_budget() {
    let mut grammar = create_document_grammar("en-US").expect("bundled grammar");
    let units: Vec<u16> = "This is the the example.".encode_utf16().collect();
    for control in [
        TaskControl {
            kind: TaskKind::DocumentSearch,
            ..context()
        },
        TaskControl {
            budget: office_wasm_bridge::TaskBudget {
                max_working_bytes: 1,
                ..Default::default()
            },
            ..context()
        },
    ] {
        let value = office_wasm_bridge::to_control(&serde_json::json!({"context": control}))
            .expect("typed control");
        assert!(
            grammar
                .check(Uint16Array::from(units.as_slice()), value)
                .is_err(),
            "domain and admission failures cannot publish diagnostics"
        );
    }
}
