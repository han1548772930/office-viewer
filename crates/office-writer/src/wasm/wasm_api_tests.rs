//! Browser binding drafts. The crate's PDF tests configure run_in_browser.

use super::{ExportResult, write_office_utf8};
use js_sys::{ArrayBuffer, ArrayBufferOptions, Reflect, Uint8Array};
use office_wasm_bridge::{self as bridge, TaskBudget, TaskControl, TaskKind};
use std::future::{self, Future};
use std::task::Poll;
use wasm_bindgen::JsValue;
use wasm_bindgen_test::wasm_bindgen_test;

fn control(input: u32, working: u32) -> JsValue {
    bridge::to_control(&TaskControl {
        protocol_version: bridge::CONTROL_VERSION,
        request_id: "writer-utf8".into(),
        unit_id: "document".into(),
        base_revision: 7,
        kind: TaskKind::Export,
        budget: TaskBudget {
            max_input_bytes: input,
            max_output_bytes: 4 * 1024 * 1024,
            max_working_bytes: working,
        },
    })
    .expect("control serializes")
}

fn options() -> JsValue {
    bridge::to_control(&serde_json::json!({ "format": "docx" })).expect("options serialize")
}

fn error_code(result: Result<ExportResult, JsValue>) -> String {
    let error = match result {
        Ok(_) => panic!("invalid writer input must fail before producing a native file"),
        Err(error) => error,
    };
    let error = Reflect::get(&error, &JsValue::from_str("error")).expect("structured error");
    Reflect::get(&error, &JsValue::from_str("code"))
        .expect("stable error code")
        .as_string()
        .expect("string error code")
}

#[wasm_bindgen_test(async)]
async fn utf8_snapshot_has_one_owned_copy_and_releases_its_input() {
    let source = r#"{"kind":"document","name":"中文 😀","blocks":[{"id":"p","type":"paragraph","runs":[{"text":"é 中文 😀"}]}]}"#;
    let input = Uint8Array::from(source.as_bytes());
    let live = bridge::buffer_pool_stats().live_bytes;
    let mut output = write_office_utf8(
        "document".into(),
        input.clone(),
        control(source.len() as u32, 8 * 1024 * 1024),
        options(),
    )
    .await
    .expect("valid UTF-8 export");
    assert_eq!(output.transfer.input_copies, 1);
    assert_eq!(output.transfer.input_bytes, source.len() as u64);
    assert_eq!(output.transfer.rust_buffer_clones, 0);
    assert_eq!(
        bridge::buffer_pool_stats().live_bytes,
        live,
        "retained input is released before returning the output owner"
    );
    assert_eq!(
        input.to_vec(),
        source.as_bytes(),
        "the caller keeps its independent buffer"
    );
    let bytes = output.copy_bytes().expect("independent result");
    assert_eq!(
        bytes.slice(0, 2).to_vec(),
        b"PK",
        "a real Office ZIP must be written"
    );
    assert!(
        !bridge::is_linear_memory_buffer(&bytes.buffer()),
        "output must be independently transferable"
    );
}

#[wasm_bindgen_test(async)]
async fn budgets_and_bad_utf8_fail_without_retaining_input() {
    let live = bridge::buffer_pool_stats().live_bytes;
    let input = Uint8Array::from(&b"not-json"[..]);
    assert_eq!(
        error_code(
            write_office_utf8("document".into(), input.clone(), control(7, 64), options()).await
        ),
        "WASM_MEMORY_LIMIT"
    );
    assert_eq!(
        error_code(write_office_utf8("document".into(), input, control(8, 15), options()).await),
        "WASM_MEMORY_LIMIT"
    );
    let invalid = Uint8Array::from(&[0xffu8, 0xfe][..]);
    assert_eq!(
        error_code(write_office_utf8("document".into(), invalid, control(2, 64), options()).await),
        "INVALID_MODEL"
    );
    assert_eq!(
        bridge::buffer_pool_stats().live_bytes,
        live,
        "error paths release retained input storage"
    );
}

async fn grow_after_yield(input: Uint8Array, buffer: &ArrayBuffer, working: u32) -> String {
    let mut task = Box::pin(write_office_utf8(
        "document".into(),
        input,
        control(64, working),
        options(),
    ));
    future::poll_fn(|context| {
        assert!(
            task.as_mut().poll(context).is_pending(),
            "writer must actually yield before its input copy"
        );
        Poll::Ready(())
    })
    .await;
    buffer.resize(32).expect("grow caller-owned buffer");
    error_code(task.await)
}

#[wasm_bindgen_test(async)]
async fn input_growth_cannot_bypass_working_budget_after_yield() {
    let buffer = ArrayBuffer::new_with_options(8, &ArrayBufferOptions::new(64));
    let input = Uint8Array::new(buffer.as_ref());
    assert_eq!(
        grow_after_yield(input, &buffer, 16).await,
        "WASM_MEMORY_LIMIT"
    );
}

#[wasm_bindgen_test(async)]
async fn out_of_bounds_views_are_not_treated_as_empty_snapshots() {
    let buffer = ArrayBuffer::new_with_options(8, &ArrayBufferOptions::new(64));
    let input = Uint8Array::new_with_byte_offset_and_length(buffer.as_ref(), 0, 8);
    buffer.resize(4).expect("shrink fixed-length source");
    assert_eq!(
        error_code(write_office_utf8("document".into(), input, control(64, 128), options()).await),
        "WASM_BUFFER_OUT_OF_BOUNDS"
    );
}

#[wasm_bindgen_test]
fn output_budget_failure_keeps_result_for_retry_without_counting_a_copy() {
    let context: TaskControl = bridge::from_control(control(64, 12)).expect("context");
    let mut output = ExportResult::from_parts(
        vec![1; 8],
        Vec::new(),
        context,
        bridge::BoundaryCopyStats::default(),
    );
    assert!(
        output.copy_bytes().is_err(),
        "WASM bytes and JS output must fit together"
    );
    assert_eq!(output.transfer.output_copies, 0);
    output.context.budget.max_working_bytes = 16;
    assert_eq!(
        output
            .copy_bytes()
            .expect("retry with sufficient budget")
            .length(),
        8
    );
    assert_eq!(output.transfer.output_copies, 1);
}
