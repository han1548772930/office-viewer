use super::*;
use js_sys::{Reflect, Uint8Array};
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
    to_control(&serde_json::json!({"version":1,"index":0,"width":794,"height":1124,"pixelWidth":16,"pixelHeight":24})).unwrap()
}
fn field(value: &JsValue, name: &str) -> JsValue {
    Reflect::get(value, &JsValue::from_str(name)).unwrap()
}

#[wasm_bindgen_test]
fn title_and_raster_copies_are_distinct_from_independent_output() {
    let control = context();
    let title = "中文 😀";
    let mut writer = create_pdf_writer(to_control(&control).unwrap(), title.into()).unwrap();
    assert_eq!(
        field(&writer.progress().unwrap(), "inputBytes")
            .as_f64()
            .unwrap(),
        title.len() as f64
    );
    let bytes = include_bytes!("../tests/fixtures/pdf-page.jpg");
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
    assert!(create_pdf_writer(to_control(&control).unwrap(), "中文".into()).is_err());
    let mut writer = create_pdf_writer(to_control(&context()).unwrap(), String::new()).unwrap();
    let invalid = to_control(&serde_json::json!({"version":1,"index":0,"width":1,"height":1,"pixelWidth":1,"pixelHeight":1,"extra":true})).unwrap();
    assert!(
        writer
            .append_page(invalid, Uint8Array::new_with_length(1))
            .is_err()
    );
    assert!(writer.progress().is_err() && writer.finish().is_err());
}
