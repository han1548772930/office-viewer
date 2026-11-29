#![cfg(target_arch="wasm32")]
//! Deferred real Promise/DTO/linear-memory binding contracts in a Worker.
use js_sys::{Uint8Array,WebAssembly};
use office_wasm_bridge::{TaskControl,TaskKind,TaskBudget,CONTROL_VERSION,to_control,from_control};
use serde_json::Value;
use wasm_bindgen::JsCast;
use wasm_bindgen_test::*;

wasm_bindgen_test_configure!(run_in_dedicated_worker);
const FIXTURE:&[u8]=include_bytes!("../../../tests/fixtures/docs/legacy-section-snapshot.json");
fn context()->TaskControl{TaskControl{protocol_version:CONTROL_VERSION,request_id:"snapshot-worker".into(),unit_id:"legacy-section-snapshot".into(),base_revision:0,kind:TaskKind::Parse,budget:TaskBudget::default()}}
fn error_code(error:wasm_bindgen::JsValue)->String{let data:Value=from_control(error).unwrap();data["error"]["code"].as_str().unwrap().into()}

#[wasm_bindgen_test(async)]
async fn actual_worker_promise_restores_columns_and_reports_the_single_wasm_inbound_copy(){
    let input=Uint8Array::from(FIXTURE);let before=input.to_vec();
    let result=office_parser::normalize_document_snapshot(input.clone(),to_control(&context()).unwrap()).await.unwrap();let result:Value=from_control(result).unwrap();
    assert_eq!(result["normalization"]["migratedSections"],1);assert_eq!(result["normalization"]["snapshot"]["sectionSetup"]["columnProperties"][1]["width"],240.0);
    assert_eq!(result["transfer"]["inputCopies"],1);assert_eq!(result["transfer"]["inputBytes"],FIXTURE.len());assert_eq!(result["transfer"]["jsonConversions"],1);
    assert_eq!(input.to_vec(),before);assert_eq!(input.length()as usize,FIXTURE.len());
}

#[wasm_bindgen_test(async)]
async fn another_protocol_or_task_kind_is_rejected_before_source_migration(){
    for invalid_kind in [false,true]{let mut value=context();if invalid_kind{value.kind=TaskKind::Export;}else{value.protocol_version=1;}
        let error=office_parser::normalize_document_snapshot(Uint8Array::from(FIXTURE),to_control(&value).unwrap()).await.unwrap_err();
        assert_eq!(error_code(error),if invalid_kind{"WASM_CONTROL_INVALID"}else{"WASM_PROTOCOL_MISMATCH"});
    }
}

#[wasm_bindgen_test(async)]
async fn normalization_rejects_a_view_of_its_own_linear_memory_instead_of_transferring_or_reusing_it(){
    let control=to_control(&context()).unwrap();
    let memory:WebAssembly::Memory=wasm_bindgen::memory().unchecked_into();let view=Uint8Array::new(&memory.buffer());
    let error=office_parser::normalize_document_snapshot(view,control).await.unwrap_err();
    assert_eq!(error_code(error),"WASM_INPUT_ALIAS");
}

#[wasm_bindgen_test(async)]
async fn worker_normalization_enforces_the_input_budget_before_allocating_the_owned_rust_json(){
    let mut value=context();value.budget.max_input_bytes=1;
    let error=office_parser::normalize_document_snapshot(Uint8Array::from(FIXTURE),to_control(&value).unwrap()).await.unwrap_err();
    assert_eq!(error_code(error),"WASM_MEMORY_LIMIT");
}
