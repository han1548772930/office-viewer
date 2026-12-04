//! Fallible JavaScript operations at the bulk-buffer boundary.

use crate::BridgeError;
use crate::dto;
use js_sys::{Float64Array, Uint8Array, Uint32Array};
use wasm_bindgen::{JsCast, JsValue, prelude::wasm_bindgen};

#[wasm_bindgen]
extern "C" {
    #[wasm_bindgen(js_name = Uint8Array)]
    type FallibleByteArray;

    #[wasm_bindgen(constructor, catch, js_class = "Uint8Array")]
    fn allocate_bytes(length: u32) -> Result<FallibleByteArray, JsValue>;

    // TypedArray.prototype.values validates the actual view, including an
    // out-of-bounds fixed-length view over a resized (still attached) buffer.
    // Creating a zero-length view of its buffer alone cannot detect that case.
    #[wasm_bindgen(method, catch, js_name = values)]
    fn checked_values(this: &FallibleByteArray) -> Result<JsValue, JsValue>;

    #[wasm_bindgen(js_name = Uint32Array)]
    type FallibleIndexArray;

    #[wasm_bindgen(constructor, catch, js_class = "Uint32Array")]
    fn allocate_indices(length: u32) -> Result<FallibleIndexArray, JsValue>;

    #[wasm_bindgen(js_name = Float64Array)]
    type FallibleNumberArray;

    #[wasm_bindgen(constructor, catch, js_class = "Float64Array")]
    fn allocate_numbers(length: u32) -> Result<FallibleNumberArray, JsValue>;
}

pub(crate) fn validate_view(view: &JsValue) -> Result<(), JsValue> {
    // All three callers provide a numeric TypedArray. The generic intrinsic
    // checks its internal buffer/offset/length without reading payload values.
    view.unchecked_ref::<FallibleByteArray>()
        .checked_values()
        .map(|_| ())
        .map_err(|_| {
            dto::error_to_js(BridgeError::new(
                "WASM_BUFFER_OUT_OF_BOUNDS",
                "Input TypedArray no longer fits its resized buffer",
            ))
        })
}

fn allocation_error(_: JsValue) -> JsValue {
    dto::error_to_js(BridgeError::new(
        "WASM_MEMORY_LIMIT",
        "Unable to allocate an independent output TypedArray",
    ))
}

pub(crate) fn bytes(length: u32) -> Result<Uint8Array, JsValue> {
    FallibleByteArray::allocate_bytes(length)
        .map(JsCast::unchecked_into)
        .map_err(allocation_error)
}

pub(crate) fn indices(length: u32) -> Result<Uint32Array, JsValue> {
    FallibleIndexArray::allocate_indices(length)
        .map(JsCast::unchecked_into)
        .map_err(allocation_error)
}

pub(crate) fn numbers(length: u32) -> Result<Float64Array, JsValue> {
    FallibleNumberArray::allocate_numbers(length)
        .map(JsCast::unchecked_into)
        .map_err(allocation_error)
}
