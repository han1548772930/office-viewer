use super::*;
use js_sys::{ArrayBuffer, ArrayBufferOptions, Reflect, Uint8Array};
use office_wasm_bridge::{CONTROL_VERSION, TaskBudget};
use wasm_bindgen_test::{wasm_bindgen_test, wasm_bindgen_test_configure};

wasm_bindgen_test_configure!(run_in_browser);

fn context() -> TaskControl {
    TaskControl {
        protocol_version: CONTROL_VERSION,
        request_id: "pdf-test".into(),
        unit_id: "doc".into(),
        base_revision: 7,
        kind: TaskKind::Export,
        budget: TaskBudget {
            max_input_bytes: 1_000_000,
            max_output_bytes: 1_000_000,
            max_working_bytes: 4_000_000,
        },
    }
}
fn page() -> JsValue {
    bridge::to_control(&serde_json::json!({"version":1,"index":0,"width":794,"height":1124,"pixelWidth":16,"pixelHeight":24})).unwrap()
}
fn field(value: &JsValue, name: &str) -> JsValue {
    Reflect::get(value, &JsValue::from_str(name)).unwrap()
}

#[wasm_bindgen_test]
fn title_and_raster_copies_are_distinct_from_independent_output() {
    let control = context();
    let title = "中文 😀";
    let mut writer = create_pdf_writer_utf8(
        bridge::to_control(&control).unwrap(),
        Uint8Array::from(title.as_bytes()),
    )
    .unwrap();
    assert_eq!(
        field(&writer.progress().unwrap(), "inputBytes")
            .as_f64()
            .unwrap(),
        title.len() as f64
    );
    let bytes = include_bytes!("../../tests/fixtures/pdf-page.jpg");
    writer
        .append_page(page(), Uint8Array::from(bytes.as_slice()))
        .unwrap();
    let mut output = writer.finish().unwrap();
    let copy = output.copy_bytes().unwrap();
    assert!(copy.length() > bytes.len() as u32);
    let stats = field(&output.metadata().unwrap(), "transfer");
    assert_eq!(field(&stats, "inputCopies").as_f64(), Some(2.0));
    assert_eq!(
        field(&stats, "inputBytes").as_f64(),
        Some((title.len() + bytes.len()) as f64)
    );
    assert_eq!(field(&stats, "outputCopies").as_f64(), Some(1.0));
    assert!(writer.finish().is_err());
}

#[wasm_bindgen_test]
fn invalid_dto_and_input_budget_release_the_native_document() {
    let mut control = context();
    control.budget.max_input_bytes = 3;
    assert!(
        create_pdf_writer_utf8(
            bridge::to_control(&control).unwrap(),
            Uint8Array::from("中文".as_bytes())
        )
        .is_err()
    );
    let mut writer = create_pdf_writer_utf8(
        bridge::to_control(&context()).unwrap(),
        Uint8Array::new_with_length(0),
    )
    .unwrap();
    let invalid = bridge::to_control(&serde_json::json!({"version":1,"index":0,"width":1,"height":1,"pixelWidth":1,"pixelHeight":1,"extra":true})).unwrap();
    assert!(
        writer
            .append_page(invalid, Uint8Array::new_with_length(1))
            .is_err()
    );
    assert!(writer.progress().is_err() && writer.finish().is_err());
}

fn failure_code<T>(result: Result<T, JsValue>) -> String {
    let error = match result {
        Ok(_) => panic!("invalid PDF input must not produce an owner or progress"),
        Err(error) => error,
    };
    let wrapped = field(&error, "error");
    let error = if wrapped.is_undefined() {
        error
    } else {
        wrapped
    };
    field(&error, "code")
        .as_string()
        .expect("stable PDF failure code")
}

#[wasm_bindgen_test]
fn title_utf8_and_two_input_copies_are_admitted_before_native_construction() {
    let live = bridge::buffer_pool_stats().live_bytes;
    let mut control = context();
    control.budget.max_working_bytes = 11;
    assert_eq!(
        failure_code(create_pdf_writer_utf8(
            bridge::to_control(&control).unwrap(),
            Uint8Array::from("中文".as_bytes())
        )),
        "WASM_MEMORY_LIMIT"
    );
    assert_eq!(
        failure_code(create_pdf_writer_utf8(
            bridge::to_control(&context()).unwrap(),
            Uint8Array::from(&[0xffu8][..])
        )),
        "PDF_INVALID_INPUT"
    );
    assert_eq!(
        failure_code(create_pdf_writer_utf8(
            bridge::to_control(&context()).unwrap(),
            Uint8Array::new_with_length(65_537)
        )),
        "PDF_INVALID_INPUT"
    );
    assert_eq!(
        bridge::buffer_pool_stats().live_bytes,
        live,
        "rejected titles must release managed input"
    );
}

#[wasm_bindgen_test]
fn out_of_bounds_title_is_not_a_valid_empty_pdf_title() {
    let buffer = ArrayBuffer::new_with_options(8, &ArrayBufferOptions::new(16));
    let title = Uint8Array::new_with_byte_offset_and_length(buffer.as_ref(), 0, 8);
    buffer.resize(4).expect("shrink the fixed title view");
    assert_eq!(
        failure_code(create_pdf_writer_utf8(
            bridge::to_control(&context()).unwrap(),
            title
        )),
        "WASM_BUFFER_OUT_OF_BOUNDS"
    );
}

#[wasm_bindgen_test]
fn page_preflight_counts_live_js_and_wasm_jpeg_and_consumes_failed_owner() {
    let bytes = include_bytes!("../../tests/fixtures/pdf-page.jpg");
    let mut writer = create_pdf_writer_utf8(
        bridge::to_control(&context()).unwrap(),
        Uint8Array::new_with_length(0),
    )
    .unwrap();
    let retained = writer
        .document
        .as_ref()
        .expect("live writer")
        .retained_bytes();
    writer.context.budget.max_working_bytes = (retained + bytes.len() * 2 - 1) as u32;
    let live = bridge::buffer_pool_stats().live_bytes;
    assert_eq!(
        failure_code(writer.append_page(page(), Uint8Array::from(bytes.as_slice()))),
        "WASM_MEMORY_LIMIT"
    );
    assert_eq!(
        writer.transfer.input_copies, 0,
        "budget failure happens before copying the JPEG"
    );
    assert_eq!(
        bridge::buffer_pool_stats().live_bytes,
        live,
        "failed ingress cannot retain a buffer"
    );
    assert_eq!(failure_code(writer.progress()), "PDF_WRITER_RELEASED");
    assert_eq!(failure_code(writer.finish()), "PDF_WRITER_RELEASED");
}
