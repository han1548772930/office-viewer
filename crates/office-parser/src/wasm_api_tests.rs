//! Unexecuted browser binding regressions for the shared parser boundary.

use super::{normalize_document_snapshot, parse};
use crate::model::{ParseEnvelope, ParseFailure};
use js_sys::{ArrayBuffer, ArrayBufferOptions, Reflect, Uint8Array};
use office_wasm_bridge::{self as bridge, TaskBudget, TaskControl, TaskKind};
use std::future::{self, Future};
use std::task::Poll;
use wasm_bindgen::JsValue;
use wasm_bindgen_test::{wasm_bindgen_test, wasm_bindgen_test_configure};

wasm_bindgen_test_configure!(run_in_dedicated_worker);

fn control() -> JsValue {
    bridge::to_control(&TaskControl {
        protocol_version: bridge::CONTROL_VERSION,
        request_id: "parser-buffer-growth".into(),
        unit_id: "book".into(),
        base_revision: 0,
        kind: TaskKind::Parse,
        budget: TaskBudget {
            max_input_bytes: 64,
            max_output_bytes: 64,
            max_working_bytes: 8,
        },
    })
    .expect("fixture control must serialize")
}

fn never_parse(_: &[u8], _: &str) -> Result<ParseEnvelope, ParseFailure> {
    panic!("an over-budget input must fail before reaching the format parser");
}

async fn grow_while_pending(
    operation: impl Future<Output = Result<JsValue, JsValue>>,
    buffer: &ArrayBuffer,
) {
    let mut operation = Box::pin(operation);
    future::poll_fn(|context| {
        assert!(
            operation.as_mut().poll(context).is_pending(),
            "the binding must really yield after its initial input checks"
        );
        Poll::Ready(())
    })
    .await;
    buffer
        .resize(32)
        .expect("fixture must support resizable ArrayBuffer");
    let error = operation
        .await
        .expect_err("growth cannot bypass the working limit");
    let detail = Reflect::get(&error, &JsValue::from_str("error")).expect("error envelope");
    assert_eq!(
        Reflect::get(&detail, &JsValue::from_str("code"))
            .expect("error code")
            .as_string()
            .as_deref(),
        Some("WASM_MEMORY_LIMIT"),
        "a valid input-size budget does not override a smaller working budget"
    );
}

#[wasm_bindgen_test(async)]
async fn parsing_rechecks_working_budget_after_the_input_grows_during_yield() {
    let buffer = ArrayBuffer::new_with_options(8, &ArrayBufferOptions::new(64));
    let bytes = Uint8Array::new(buffer.as_ref());
    grow_while_pending(
        parse(bytes, "fixture.xlsx".into(), control(), never_parse, false),
        &buffer,
    )
    .await;
}

#[wasm_bindgen_test(async)]
async fn snapshot_normalization_rechecks_working_budget_after_yield() {
    let buffer = ArrayBuffer::new_with_options(8, &ArrayBufferOptions::new(64));
    let bytes = Uint8Array::new(buffer.as_ref());
    grow_while_pending(normalize_document_snapshot(bytes, control()), &buffer).await;
}

#[wasm_bindgen_test(async)]
async fn xml_import_obeys_expanded_output_budget_and_releases_failed_owner() {
    let source = Uint8Array::from(b"<r><item>1</item><item>2</item></r>".as_slice());
    let mut context = TaskControl {
        protocol_version: bridge::CONTROL_VERSION,
        request_id: "xml-budget".into(),
        unit_id: "xml-book".into(),
        base_revision: 1,
        kind: TaskKind::Parse,
        budget: TaskBudget {
            max_input_bytes: 4096,
            max_output_bytes: 1,
            max_working_bytes: 1_000_000,
        },
    };
    let rejected = super::parse_office(
        source.clone(),
        "data.xml".into(),
        bridge::to_control(&context).expect("control"),
    )
    .await;
    assert!(
        rejected.is_err(),
        "expanded XML cannot escape the output budget"
    );
    context.budget.max_output_bytes = 1_000_000;
    let result = super::parse_office(
        source,
        "data.xml".into(),
        bridge::to_control(&context).expect("control"),
    )
    .await
    .expect("subsequent parse recovers");
    let transfer = Reflect::get(&result, &JsValue::from_str("transfer")).expect("transfer");
    assert_eq!(
        Reflect::get(&transfer, &JsValue::from_str("inputCopies"))
            .expect("copy count")
            .as_f64(),
        Some(1.0)
    );
    assert_eq!(
        Reflect::get(&transfer, &JsValue::from_str("outputCopies"))
            .expect("copy count")
            .as_f64(),
        Some(0.0)
    );
}
