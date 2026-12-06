//! Deferred wasm32 ownership, task context, yielding and copy contracts.
use crate::mail_merge_query_wasm;
use js_sys::{Float64Array, Object, Uint8Array, Uint32Array, WebAssembly};
use wasm_bindgen::JsCast;
use wasm_bindgen::JsValue;
use wasm_bindgen_test::wasm_bindgen_test;

fn control(kind: &str, maximum: usize) -> JsValue {
    office_wasm_bridge::to_control(&serde_json::json!({
        "context":{"protocolVersion":2,"requestId":"mail-query","unitId":"document","baseRevision":7,"kind":kind,
            "budget":{"maxInputBytes":1024,"maxOutputBytes":1024,"maxWorkingBytes":maximum}},
        "params":{"rowCount":3,"columnCount":1,"constantCount":0,"dictionaryCount":2,"characterCount":2,
            "program":[],"order":[{"column":0,"descending":true}]}
    })).expect("query control DTO")
}

fn query(
    numbers: Float64Array,
    context: JsValue,
) -> Result<mail_merge_query_wasm::TypedMailMergeQuery, JsValue> {
    mail_merge_query_wasm::create_mail_merge_query(
        numbers,
        Uint8Array::from(&[1u8, 1, 1][..]),
        Uint32Array::from(&[0u32, 1, 1][..]),
        Uint32Array::from(&[0u32, 1, 2][..]),
        Uint32Array::from(&[49u32, 57][..]),
        Uint32Array::from(&[0u32, 1][..]),
        context,
    )
}

#[wasm_bindgen_test]
async fn retained_input_and_independent_result_survive_macro_yield_and_memory_growth() {
    let input = Float64Array::from(&[1.0, 9.0, 9.0][..]);
    let mut owner = query(input.clone(), control("filter", 16 * 1024 * 1024)).expect("query owner");
    input.fill(0.0, 0, 3);
    assert!(
        owner.finish().is_err(),
        "unfinished work cannot leak a partial recipient set"
    );
    while !owner.step(1).expect("single primitive step") {
        crate::wasm_api::compute_yield()
            .await
            .expect("actual Worker macro-task yield");
    }
    let mut result = owner.finish().expect("completed owner");
    assert!(owner.step(1).is_err(), "consumed owner refuses reentry");
    let output = result.copy_indices().expect("independent indices");
    let memory: WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
    assert!(
        !Object::is(&output.buffer(), &memory.buffer()),
        "linear memory must never be transferable output"
    );
    let _ = memory.grow(0);
    assert_eq!(
        output.to_vec(),
        vec![1, 2, 0],
        "output survives memory view invalidation"
    );
    let metadata: serde_json::Value =
        office_wasm_bridge::from_control(result.metadata().expect("metadata"))
            .expect("metadata DTO");
    assert_eq!(metadata["context"]["baseRevision"], 7);
    assert_eq!(metadata["transfer"]["inputCopies"], 6);
    assert_eq!(metadata["transfer"]["inputBytes"], 67);
    assert_eq!(metadata["transfer"]["outputCopies"], 1);
    assert_eq!(metadata["transfer"]["outputBytes"], 12);
    drop(result);
    drop(owner);
    assert_eq!(
        output.to_vec(),
        vec![1, 2, 0],
        "JS result owns its bytes after Rust disposal"
    );
}

#[wasm_bindgen_test]
fn incorrect_domain_budget_and_linear_memory_inputs_are_rejected() {
    for (kind, maximum) in [("sort", 16 * 1024 * 1024), ("filter", 1)] {
        assert!(
            query(
                Float64Array::from(&[1.0, 9.0, 9.0][..]),
                control(kind, maximum)
            )
            .is_err(),
            "admission checks precede bulk copies"
        );
    }
    let memory: WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
    let alias = Float64Array::new_with_byte_offset_and_length(&memory.buffer(), 0, 3);
    assert!(
        query(alias, control("filter", 16 * 1024 * 1024)).is_err(),
        "caller must not pass the active WASM memory into allocating glue"
    );
}
