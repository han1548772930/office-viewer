#![cfg(target_arch = "wasm32")]

use js_sys::{
    Array, ArrayBuffer, ArrayBufferOptions, Float64Array, Function, Object, Reflect, Uint8Array,
    Uint16Array, Uint32Array, WebAssembly,
};
use office_wasm_bridge::{
    BoundaryCopyStats, ByteLeaseBuffer, EditorInputHost, copy_bytes_in, copy_bytes_out,
    copy_indices_in, copy_indices_out, copy_numbers_in, copy_numbers_out, copy_text_units_in,
    office_wasm_bridge_capabilities, yield_to_browser,
};
use std::cell::{Cell, RefCell};
use std::rc::Rc;
use wasm_bindgen::{JsCast, prelude::*};
use wasm_bindgen_test::*;

wasm_bindgen_test_configure!(run_in_dedicated_worker);

#[wasm_bindgen]
extern "C" {
    #[wasm_bindgen(catch, js_name = structuredClone)]
    fn clone_with_transfer(value: &JsValue, options: &JsValue) -> Result<JsValue, JsValue>;
}

// A deterministic allocation failure, with no large allocation or dev server.
// Only independent 17-element destinations fail; memory views and control DTOs
// keep using the original constructors. Always restore the Worker globals.
#[wasm_bindgen(inline_js = r#"
export function withRejectedOutputAllocation(callback) {
    const names = ['Uint8Array', 'Uint32Array', 'Float64Array'];
    const originals = names.map(name => globalThis[name]);
    try {
        names.forEach((name, index) => {
            globalThis[name] = new Proxy(originals[index], {
                construct(target, args) {
                    if (args.length === 1 && args[0] === 17) throw new RangeError('fixture allocation failure');
                    return Reflect.construct(target, args);
                }
            });
        });
        callback();
    } finally {
        names.forEach((name, index) => { globalThis[name] = originals[index]; });
    }
}
"#)]
extern "C" {
    #[wasm_bindgen(catch, js_name = withRejectedOutputAllocation)]
    fn with_rejected_output_allocation(callback: &Function) -> Result<(), JsValue>;
}

fn error_code(error: JsValue) -> String {
    let detail = Reflect::get(&error, &JsValue::from_str("error")).unwrap();
    Reflect::get(&detail, &JsValue::from_str("code"))
        .unwrap()
        .as_string()
        .unwrap()
}

fn detach(value: &JsValue, buffer: &JsValue) {
    let transfers = Array::new();
    transfers.push(buffer);
    let options = Object::new();
    Reflect::set(&options, &JsValue::from_str("transfer"), &transfers).unwrap();
    clone_with_transfer(value, &options).unwrap();
}

#[wasm_bindgen_test(async)]
async fn worker_uses_worker_timer_and_never_requires_window_or_document() {
    assert!(web_sys::window().is_none());
    let worker: web_sys::WorkerGlobalScope = js_sys::global().dyn_into().unwrap();
    let delivered = Rc::new(Cell::new(false));
    let state = delivered.clone();
    let callback = Closure::<dyn FnMut()>::new(move || state.set(true));
    let timer = worker
        .set_timeout_with_callback_and_timeout_and_arguments_0(callback.as_ref().unchecked_ref(), 0)
        .unwrap();
    yield_to_browser().await.unwrap();
    assert!(delivered.get());
    worker.clear_timeout_with_handle(timer);
    drop(callback);
    let capabilities = office_wasm_bridge_capabilities().unwrap();
    assert_eq!(
        Reflect::get(&capabilities, &JsValue::from_str("protocolVersion"))
            .unwrap()
            .as_f64(),
        Some(2.0)
    );
    assert_eq!(
        Reflect::get(&capabilities, &JsValue::from_str("domHosts"))
            .unwrap()
            .as_bool(),
        Some(false)
    );
    let error = match EditorInputHost::new(JsValue::UNDEFINED, JsValue::UNDEFINED) {
        Ok(_) => panic!("Worker must reject DOM input hosts"),
        Err(error) => error,
    };
    let nested = Reflect::get(&error, &JsValue::from_str("error")).unwrap();
    assert_eq!(
        Reflect::get(&nested, &JsValue::from_str("code"))
            .unwrap()
            .as_string()
            .as_deref(),
        Some("WASM_DOM_UNAVAILABLE")
    );
}

#[wasm_bindgen_test]
fn worker_bulk_buffers_remain_independent_across_async_boundaries() {
    let source = Uint8Array::new_with_length(3);
    source.set_index(0, 42);
    let mut stats = BoundaryCopyStats::default();
    let retained = copy_bytes_in(&source, 3, &mut stats).unwrap();
    let output = copy_bytes_out(&retained, &mut stats).unwrap();
    assert_eq!(output.get_index(0), 42);
    source.set_index(0, 99);
    assert_eq!(output.get_index(0), 42);
    assert_eq!(
        (
            stats.input_copies,
            stats.input_bytes,
            stats.output_copies,
            stats.output_bytes
        ),
        (1, 3, 1, 3)
    );
}

#[wasm_bindgen_test]
fn numeric_and_index_subviews_copy_only_the_effective_region_and_survive_growth() {
    let source = Float64Array::new_with_length(5);
    for (index, value) in [-99.0, 1.25, -2.5, f64::MAX, 99.0].into_iter().enumerate() {
        source.set_index(index as u32, value);
    }
    let index_source = Uint32Array::new_with_length(4);
    for (index, value) in [99, 7, u32::MAX, 99].into_iter().enumerate() {
        index_source.set_index(index as u32, value);
    }
    let mut stats = BoundaryCopyStats::default();
    let numbers = copy_numbers_in(&source.subarray(1, 4), 24, &mut stats).unwrap();
    let indices = copy_indices_in(&index_source.subarray(1, 3), 8, &mut stats).unwrap();
    source.set_index(1, 0.0);
    index_source.set_index(1, 0);
    assert_eq!(numbers, vec![1.25, -2.5, f64::MAX]);
    assert_eq!(indices, vec![7, u32::MAX]);
    let output_values = copy_numbers_out(&numbers, &mut stats).unwrap();
    let output_indices = copy_indices_out(&indices, &mut stats).unwrap();
    let memory: WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
    assert!(!Object::is(&output_values.buffer(), &memory.buffer()));
    assert!(!Object::is(&output_indices.buffer(), &memory.buffer()));
    memory.grow(0);
    assert_eq!(output_values.to_vec().as_slice(), numbers.as_ref());
    assert_eq!(output_indices.to_vec().as_slice(), indices.as_ref());
    assert_eq!(
        (
            stats.input_copies,
            stats.input_bytes,
            stats.output_copies,
            stats.output_bytes
        ),
        (2, 32, 2, 32)
    );
    assert_eq!(stats.rust_buffer_clones, 0);
}

#[wasm_bindgen_test]
fn numeric_budgets_reject_before_copy_and_valid_empty_buffers_are_not_detached() {
    let mut stats = BoundaryCopyStats::default();
    assert!(
        copy_text_units_in(&Uint16Array::new_with_length(0), 0, &mut stats)
            .expect("valid empty UTF-16 input")
            .is_empty(),
        "ordinary empty input is valid"
    );
    assert_eq!(
        error_code(copy_numbers_in(&Float64Array::new_with_length(2), 15, &mut stats).unwrap_err()),
        "WASM_MEMORY_LIMIT"
    );
    assert_eq!(
        error_code(copy_indices_in(&Uint32Array::new_with_length(2), 7, &mut stats).unwrap_err()),
        "WASM_MEMORY_LIMIT"
    );
    assert!(
        copy_numbers_in(&Float64Array::new_with_length(0), 0, &mut stats)
            .unwrap()
            .is_empty()
    );
    assert!(
        copy_indices_in(&Uint32Array::new_with_length(0), 0, &mut stats)
            .unwrap()
            .is_empty()
    );
    assert_eq!((stats.input_copies, stats.input_bytes), (0, 0));
}

#[wasm_bindgen_test]
fn transferred_inputs_are_rejected_instead_of_becoming_successful_empty_copies() {
    let values = Float64Array::new_with_length(2);
    let indices = Uint32Array::new_with_length(2);
    let bytes = Uint8Array::new_with_length(2);
    let text = Uint16Array::new_with_length(2);
    detach(values.as_ref(), &values.buffer());
    detach(indices.as_ref(), &indices.buffer());
    detach(bytes.as_ref(), &bytes.buffer());
    detach(text.as_ref(), &text.buffer());
    let mut stats = BoundaryCopyStats::default();
    assert_eq!(
        error_code(
            copy_text_units_in(&text, 4, &mut stats).expect_err("detached UTF-16 is not empty")
        ),
        "WASM_BUFFER_DETACHED"
    );
    assert_eq!(
        error_code(copy_numbers_in(&values, 16, &mut stats).unwrap_err()),
        "WASM_BUFFER_DETACHED"
    );
    assert_eq!(
        error_code(copy_indices_in(&indices, 8, &mut stats).unwrap_err()),
        "WASM_BUFFER_DETACHED"
    );
    assert_eq!(
        error_code(copy_bytes_in(&bytes, 2, &mut stats).unwrap_err()),
        "WASM_BUFFER_DETACHED"
    );
    assert_eq!((stats.input_copies, stats.input_bytes), (0, 0));
}

#[wasm_bindgen_test]
fn resized_out_of_bounds_views_are_not_successful_empty_inputs() {
    let buffer = ArrayBuffer::new_with_options(64, &ArrayBufferOptions::new(128));
    if !Reflect::get(buffer.as_ref(), &JsValue::from_str("resize"))
        .expect("ArrayBuffer capability must be readable")
        .is_function()
    {
        console_log!("NOT COVERED: resizable ArrayBuffer unavailable; rerun in a current browser");
        return;
    }
    let bytes = Uint8Array::new_with_byte_offset_and_length(buffer.as_ref(), 16, 2);
    let indices = Uint32Array::new_with_byte_offset_and_length(buffer.as_ref(), 16, 2);
    let numbers = Float64Array::new_with_byte_offset_and_length(buffer.as_ref(), 16, 2);
    let text = Uint16Array::new_with_byte_offset_and_length(buffer.as_ref(), 16, 2);
    let empty = Uint8Array::new_with_byte_offset_and_length(buffer.as_ref(), 0, 0);
    buffer.resize(8).expect("fixture buffer must shrink");
    assert_eq!(
        buffer.byte_length(),
        8,
        "the buffer is attached, only its views are invalid"
    );
    let mut stats = BoundaryCopyStats::default();
    assert_eq!(
        error_code(
            copy_text_units_in(&text, 4, &mut stats).expect_err("out-of-bounds UTF-16 must fail")
        ),
        "WASM_BUFFER_OUT_OF_BOUNDS"
    );
    assert_eq!(
        error_code(
            copy_bytes_in(&bytes, 2, &mut stats).expect_err("out-of-bounds bytes must fail")
        ),
        "WASM_BUFFER_OUT_OF_BOUNDS"
    );
    assert_eq!(
        error_code(
            copy_indices_in(&indices, 8, &mut stats).expect_err("out-of-bounds indices must fail")
        ),
        "WASM_BUFFER_OUT_OF_BOUNDS"
    );
    assert_eq!(
        error_code(
            copy_numbers_in(&numbers, 16, &mut stats).expect_err("out-of-bounds numbers must fail")
        ),
        "WASM_BUFFER_OUT_OF_BOUNDS"
    );
    assert!(
        copy_bytes_in(&empty, 0, &mut stats)
            .expect("a valid empty view remains accepted")
            .is_empty(),
        "empty input stays empty"
    );
    assert_eq!(
        (stats.input_copies, stats.input_bytes),
        (0, 0),
        "rejected views never report copied payload"
    );
    buffer
        .resize(64)
        .expect("fixture buffer must recover its size");
    assert_eq!(
        copy_text_units_in(&text, 4, &mut stats)
            .expect("restored UTF-16 view")
            .len(),
        2
    );
    assert_eq!(
        copy_bytes_in(&bytes, 2, &mut stats)
            .expect("restored byte view is readable")
            .len(),
        2
    );
    assert_eq!(
        copy_indices_in(&indices, 8, &mut stats)
            .expect("restored index view is readable")
            .len(),
        2
    );
    assert_eq!(
        copy_numbers_in(&numbers, 16, &mut stats)
            .expect("restored number view is readable")
            .len(),
        2
    );
    assert_eq!((stats.input_copies, stats.input_bytes), (4, 30));
}

#[wasm_bindgen_test]
fn output_allocation_errors_preserve_owners_and_copy_accounting() {
    let source = Uint8Array::new_with_length(17);
    source.set_index(0, 42);
    let owner = Rc::new(RefCell::new(
        ByteLeaseBuffer::new(source, 17).expect("fixture owner must allocate"),
    ));
    let captured = Rc::clone(&owner);
    let callback = Closure::<dyn FnMut()>::new(move || {
        let mut stats = BoundaryCopyStats::default();
        assert_eq!(
            error_code(
                copy_bytes_out(&[7; 17], &mut stats)
                    .expect_err("byte allocation is fault-injected")
            ),
            "WASM_MEMORY_LIMIT"
        );
        assert_eq!(
            error_code(
                copy_indices_out(&[7; 17], &mut stats)
                    .expect_err("index allocation is fault-injected")
            ),
            "WASM_MEMORY_LIMIT"
        );
        assert_eq!(
            error_code(
                copy_numbers_out(&[7.0; 17], &mut stats)
                    .expect_err("number allocation is fault-injected")
            ),
            "WASM_MEMORY_LIMIT"
        );
        assert_eq!(
            (stats.output_copies, stats.output_bytes),
            (0, 0),
            "failed allocations did not copy results"
        );
        assert_eq!(
            error_code(
                captured
                    .borrow_mut()
                    .copy_bytes()
                    .expect_err("owner output allocation must also be caught")
            ),
            "WASM_MEMORY_LIMIT"
        );
    });
    with_rejected_output_allocation(callback.as_ref().unchecked_ref())
        .expect("injected errors must return through Result");
    drop(callback);
    let mut owner = owner.borrow_mut();
    let result = owner
        .copy_bytes()
        .expect("a failed destination allocation leaves the owner usable");
    assert_eq!(
        result.get_index(0),
        42,
        "the retained source survives the failure"
    );
    owner
        .dispose()
        .expect("the owner remains releasable after recovery");
    let mut stats = BoundaryCopyStats::default();
    assert_eq!(
        copy_indices_out(&[9; 17], &mut stats)
            .expect("index allocation recovers")
            .length(),
        17
    );
    assert_eq!(
        copy_numbers_out(&[9.0; 17], &mut stats)
            .expect("number allocation recovers")
            .length(),
        17
    );
    assert_eq!((stats.output_copies, stats.output_bytes), (2, 204));
}

#[wasm_bindgen_test]
fn every_bulk_input_rejects_the_current_linear_memory_buffer() {
    let memory: WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
    let mut stats = BoundaryCopyStats::default();
    let text = Uint16Array::new_with_byte_offset_and_length(&memory.buffer(), 0, 1);
    assert_eq!(
        error_code(
            copy_text_units_in(&text, 2, &mut stats).expect_err("UTF-16 alias may detach on grow")
        ),
        "WASM_INPUT_ALIAS"
    );
    let numbers = Float64Array::new_with_byte_offset_and_length(&memory.buffer(), 0, 1);
    assert_eq!(
        error_code(copy_numbers_in(&numbers, 8, &mut stats).unwrap_err()),
        "WASM_INPUT_ALIAS"
    );
    let indices = Uint32Array::new_with_byte_offset_and_length(&memory.buffer(), 0, 1);
    assert_eq!(
        error_code(copy_indices_in(&indices, 4, &mut stats).unwrap_err()),
        "WASM_INPUT_ALIAS"
    );
    let bytes = Uint8Array::new_with_byte_offset_and_length(&memory.buffer(), 0, 1);
    assert_eq!(
        error_code(copy_bytes_in(&bytes, 1, &mut stats).unwrap_err()),
        "WASM_INPUT_ALIAS"
    );
    assert_eq!((stats.input_copies, stats.input_bytes), (0, 0));
}

#[wasm_bindgen_test]
fn shared_inputs_cannot_bypass_the_ordinary_worker_buffer_contract() {
    let constructor = Reflect::get(&js_sys::global(), &JsValue::from_str("SharedArrayBuffer"))
        .expect("Worker global property must be readable");
    if !constructor.is_function() {
        // This branch is explicitly not evidence for shared-memory rejection.
        // The unified browser suite must also run with COOP/COEP enabled.
        console_log!("NOT COVERED: SharedArrayBuffer unavailable; rerun in an isolated Worker");
        return;
    }
    for length in [0, 16] {
        let shared = js_sys::SharedArrayBuffer::new(length);
        let bytes = Uint8Array::new(shared.as_ref());
        let numbers = Float64Array::new(shared.as_ref());
        let indices = Uint32Array::new(shared.as_ref());
        let text = Uint16Array::new(shared.as_ref());
        let mut stats = BoundaryCopyStats::default();
        assert_eq!(
            error_code(
                copy_text_units_in(&text, 16, &mut stats)
                    .expect_err("shared UTF-16 is not a snapshot")
            ),
            "WASM_INPUT_SHARED"
        );
        assert_eq!(
            error_code(
                copy_bytes_in(&bytes, 16, &mut stats)
                    .expect_err("shared byte input has no single-owner snapshot")
            ),
            "WASM_INPUT_SHARED"
        );
        assert_eq!(
            error_code(
                copy_numbers_in(&numbers, 16, &mut stats)
                    .expect_err("shared numeric input has no single-owner snapshot")
            ),
            "WASM_INPUT_SHARED"
        );
        assert_eq!(
            error_code(
                copy_indices_in(&indices, 16, &mut stats)
                    .expect_err("shared index input has no single-owner snapshot")
            ),
            "WASM_INPUT_SHARED"
        );
        assert_eq!((stats.input_copies, stats.input_bytes), (0, 0));
    }
}
