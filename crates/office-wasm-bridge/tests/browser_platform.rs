#![cfg(target_arch = "wasm32")]

use js_sys::{Object, Promise, Reflect, Uint8Array, WebAssembly};
use office_wasm_bridge::{
    BoundaryCopyStats, BridgeError, ByteLeaseBuffer, CanvasDomHost, EditorInputHost,
    JS_SAFE_INTEGER, copy_bytes_in, copy_bytes_out, error_to_js, from_control, to_control,
    yield_to_browser,
};
use serde::{Deserialize, Serialize};
use std::{cell::Cell, collections::BTreeMap, rc::Rc};
use wasm_bindgen::{JsCast, prelude::*};
use wasm_bindgen_futures::JsFuture;
use wasm_bindgen_test::*;

wasm_bindgen_test_configure!(run_in_browser);

#[wasm_bindgen_test]
fn nested_control_dtos_reject_unknown_fields_without_json_staging() {
    #[derive(Deserialize)]
    #[serde(deny_unknown_fields)]
    struct Settings {
        enabled: bool,
    }
    #[derive(Deserialize)]
    #[serde(deny_unknown_fields)]
    struct Envelope {
        rows: Vec<Settings>,
    }
    let input = to_control(&serde_json::json!({"rows":[{"enabled":true}]})).unwrap();
    let decoded: Envelope = from_control(input).unwrap();
    assert!(
        decoded.rows[0].enabled,
        "valid nested controls must retain their typed payload"
    );
    for input in [
        serde_json::json!({"rows":[{"enabled":true,"unknown":1}]}),
        serde_json::json!({"rows":[],"unknown":1}),
    ] {
        assert!(
            from_control::<Envelope>(to_control(&input).unwrap()).is_err(),
            "unknown control fields must fail at every object level"
        );
    }
}

fn error_code(error: JsValue) -> String {
    let detail = Reflect::get(&error, &JsValue::from_str("error")).unwrap();
    Reflect::get(&detail, &JsValue::from_str("code"))
        .unwrap()
        .as_string()
        .unwrap()
}

#[wasm_bindgen_test]
fn structured_dto_preserves_objects_nulls_and_rejects_unsafe_integers() {
    #[derive(Debug, Serialize, Deserialize, PartialEq)]
    struct Payload {
        index: BTreeMap<String, u64>,
        absent: Option<String>,
    }
    let payload = Payload {
        index: BTreeMap::from([("row".into(), 7)]),
        absent: None,
    };
    let js = to_control(&payload).unwrap();
    assert!(
        Reflect::get(&js, &JsValue::from_str("absent"))
            .unwrap()
            .is_null()
    );
    let index = Reflect::get(&js, &JsValue::from_str("index")).unwrap();
    assert_eq!(
        Reflect::get(&index, &JsValue::from_str("row"))
            .unwrap()
            .as_f64(),
        Some(7.0)
    );
    assert_eq!(from_control::<Payload>(js).unwrap(), payload);
    assert_eq!(
        error_code(to_control(&(JS_SAFE_INTEGER + 1)).unwrap_err()),
        "WASM_CONTROL_SERIALIZATION"
    );
}

#[wasm_bindgen_test]
fn typed_array_offsets_have_one_inbound_and_one_effective_outbound_copy() {
    let source = Uint8Array::new_with_length(8);
    for index in 0..8 {
        source.set_index(index, index as u8);
    }
    let mut stats = BoundaryCopyStats::default();
    let retained = copy_bytes_in(&source.subarray(2, 5), 3, &mut stats).unwrap();
    assert_eq!(retained, vec![2, 3, 4]);
    assert_eq!(stats.input_copies, 1);
    assert_eq!(stats.input_bytes, 3);
    let output = copy_bytes_out(&retained, &mut stats).unwrap();
    assert_eq!(output.to_vec().as_slice(), retained.as_ref());
    assert_eq!(output.byte_offset(), 0);
    assert_eq!(stats.output_copies, 1);
    assert_eq!(stats.output_bytes, 3);
    assert_eq!(stats.rust_buffer_clones, 0);
    let memory: WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
    assert!(!Object::is(&output.buffer(), &memory.buffer()));
    memory.grow(0);
    assert_eq!(output.to_vec(), vec![2, 3, 4]);
    assert_eq!(
        error_code(copy_bytes_in(&source, 2, &mut stats).unwrap_err()),
        "WASM_MEMORY_LIMIT"
    );
}

#[wasm_bindgen_test]
fn leases_reject_reentry_release_stale_generation_and_memory_changes() {
    let mut owner = ByteLeaseBuffer::from_vec(vec![10, 20, 30], BoundaryCopyStats::default());
    let token = owner.begin_lease().unwrap();
    let view = owner.lease_view(token).unwrap();
    assert_eq!(view.get_index(1), 20);
    assert_eq!(
        error_code(owner.dispose().unwrap_err()),
        "WASM_LEASE_ACTIVE"
    );
    assert_eq!(
        error_code(owner.copy_bytes().unwrap_err()),
        "WASM_LEASE_ACTIVE"
    );
    assert_eq!(
        error_code(owner.metadata().unwrap_err()),
        "WASM_LEASE_ACTIVE"
    );
    assert_eq!(
        error_code(owner.end_lease(token + 1).unwrap_err()),
        "WASM_LEASE_STALE"
    );
    let memory: WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
    memory.grow(0);
    assert_eq!(view.length(), 0);
    assert_eq!(
        error_code(owner.lease_view(token).unwrap_err()),
        "WASM_MEMORY_CHANGED"
    );
    owner.end_lease(token).unwrap();
    assert_eq!(
        error_code(owner.lease_view(token).unwrap_err()),
        "WASM_LEASE_STALE"
    );
    let next = owner.begin_lease().unwrap();
    assert_ne!(next, token);
    assert_eq!(owner.lease_view(next).unwrap().get_index(1), 20);
    owner.end_lease(next).unwrap();
    owner.dispose().unwrap();
    assert_eq!(
        error_code(owner.dispose().unwrap_err()),
        "WASM_BUFFER_DISPOSED"
    );
}

#[wasm_bindgen_test]
fn leases_reject_tokens_from_other_live_owners() {
    let mut first = ByteLeaseBuffer::from_vec(vec![10], BoundaryCopyStats::default());
    let mut second = ByteLeaseBuffer::from_vec(vec![20], BoundaryCopyStats::default());
    let left = first.begin_lease().expect("first owner has a live lease");
    let right = second.begin_lease().expect("second owner has a live lease");
    assert_ne!(left, right, "simultaneous owners cannot share a token");
    assert_eq!(
        error_code(first.lease_view(right).expect_err("foreign view")),
        "WASM_LEASE_STALE",
        "a foreign lease cannot view the first buffer"
    );
    assert_eq!(
        error_code(second.end_lease(left).expect_err("foreign release")),
        "WASM_LEASE_STALE",
        "a foreign token must not free the second owner"
    );
    assert_eq!(
        second
            .lease_view(right)
            .expect("its own token still works")
            .get_index(0),
        20,
        "failed release must keep the lease active"
    );
    first.end_lease(left).expect("first release");
    second.end_lease(right).expect("second release");
}

#[wasm_bindgen_test(async)]
async fn future_yields_to_a_real_browser_timer_and_preserves_rejection_dto() {
    let window = web_sys::window().unwrap();
    let delivered = Rc::new(Cell::new(false));
    let state = delivered.clone();
    let callback = Closure::<dyn FnMut()>::new(move || state.set(true));
    let timer = window
        .set_timeout_with_callback_and_timeout_and_arguments_0(callback.as_ref().unchecked_ref(), 0)
        .unwrap();
    yield_to_browser().await.unwrap();
    assert!(delivered.get());
    window.clear_timeout_with_handle(timer);
    drop(callback);
    let rejected = JsFuture::from(Promise::reject(&error_to_js(BridgeError::new(
        "TEST_REJECTION",
        "Preserved structured failure",
    ))))
    .await
    .unwrap_err();
    assert_eq!(error_code(rejected), "TEST_REJECTION");
}

#[wasm_bindgen_test]
fn input_host_preserves_ime_focus_context_utf16_and_listener_lifetime() {
    let document = web_sys::window().unwrap().document().unwrap();
    let input: web_sys::HtmlInputElement = document
        .create_element("input")
        .unwrap()
        .dyn_into()
        .unwrap();
    input.set_type("text");
    input.set_value("A🧪B");
    document.body().unwrap().append_child(&input).unwrap();
    let context = serde_json::json!({ "unitId": "doc", "generation": 4, "modelRevision": 9 });
    let mut host =
        EditorInputHost::new(input.clone().into(), to_control(&context).unwrap()).unwrap();
    let range =
        serde_json::json!({ "context": context, "start": 1, "end": 3, "direction": "forward" });
    input
        .dispatch_event(&web_sys::Event::new("compositionstart").unwrap())
        .unwrap();
    assert!(!host.focus_and_select(to_control(&range).unwrap()).unwrap());
    input
        .dispatch_event(&web_sys::Event::new("compositionend").unwrap())
        .unwrap();
    assert!(host.focus_and_select(to_control(&range).unwrap()).unwrap());
    assert_eq!(input.selection_start().unwrap(), Some(1));
    assert_eq!(input.selection_end().unwrap(), Some(3));
    assert_eq!(
        document.active_element().unwrap(),
        input.clone().unchecked_into::<web_sys::Element>()
    );
    let next = serde_json::json!({ "unitId": "doc", "generation": 5, "modelRevision": 10 });
    host.update_context(to_control(&next).unwrap()).unwrap();
    assert!(!host.focus_and_select(to_control(&range).unwrap()).unwrap());
    host.dispose().unwrap();
    input
        .dispatch_event(&web_sys::Event::new("compositionstart").unwrap())
        .unwrap();
    let status: serde_json::Value = from_control(host.status().unwrap()).unwrap();
    assert_eq!(status["disposed"], true);
    assert_eq!(status["composing"], false);
    input.remove();
}

#[wasm_bindgen_test]
fn canvas_host_sets_css_geometry_and_rejects_disposed_handle() {
    let document = web_sys::window().unwrap().document().unwrap();
    let canvas: web_sys::HtmlCanvasElement = document
        .create_element("canvas")
        .unwrap()
        .dyn_into()
        .unwrap();
    let mut host = CanvasDomHost::new(canvas.clone()).unwrap();
    host.set_css_size(320.0, 240.0).unwrap();
    assert_eq!(canvas.style().get_property_value("width").unwrap(), "320px");
    assert_eq!(
        canvas.style().get_property_value("height").unwrap(),
        "240px"
    );
    assert!(host.set_css_size(f64::NAN, 240.0).is_err());
    host.dispose();
    assert_eq!(
        error_code(host.set_css_size(1.0, 1.0).unwrap_err()),
        "WASM_DOM_DISPOSED"
    );
}

#[wasm_bindgen_test]
fn input_focus_cannot_publish_a_stale_selection_after_synchronous_value_change() {
    let document = web_sys::window()
        .expect("browser")
        .document()
        .expect("document");
    let input: web_sys::HtmlInputElement = document
        .create_element("input")
        .expect("input")
        .dyn_into()
        .expect("text input");
    input.set_value("original");
    document
        .body()
        .expect("body")
        .append_child(&input)
        .expect("attach host");
    let context =
        serde_json::json!({ "unitId": "focus-reentry", "generation": 1, "modelRevision": 1 });
    let mut host =
        EditorInputHost::new(input.clone().into(), to_control(&context).expect("context"))
            .expect("host");
    let target = input.clone();
    let listener = Closure::<dyn FnMut(web_sys::Event)>::new(move |_| target.set_value("changed!"));
    input
        .add_event_listener_with_callback("focus", listener.as_ref().unchecked_ref())
        .expect("focus handler");
    let range =
        serde_json::json!({ "context": context, "start": 0, "end": 3, "direction": "forward" });
    assert!(
        !host
            .focus_and_select(to_control(&range).expect("selection"))
            .expect("focus result"),
        "same-length replacement during focus must invalidate the old logical selection"
    );
    assert_eq!(input.value(), "changed!");
    assert_ne!(
        input.selection_end().expect("selection end"),
        Some(3),
        "stale range must not be published"
    );
    input
        .remove_event_listener_with_callback("focus", listener.as_ref().unchecked_ref())
        .expect("remove handler");
    host.dispose().expect("dispose host");
    input.remove();
}

#[wasm_bindgen_test]
fn disabled_detached_and_redirected_focus_do_not_report_selection_success() {
    let document = web_sys::window()
        .expect("browser")
        .document()
        .expect("document");
    let input: web_sys::HtmlInputElement = document
        .create_element("input")
        .expect("input")
        .dyn_into()
        .expect("text input");
    let other: web_sys::HtmlInputElement = document
        .create_element("input")
        .expect("other input")
        .dyn_into()
        .expect("text input");
    input.set_value("source");
    let context =
        serde_json::json!({ "unitId": "focus-owner", "generation": 1, "modelRevision": 1 });
    let mut host =
        EditorInputHost::new(input.clone().into(), to_control(&context).expect("context"))
            .expect("host");
    let range =
        serde_json::json!({ "context": context, "start": 0, "end": 2, "direction": "forward" });
    assert!(
        !host
            .focus_and_select(to_control(&range).expect("selection"))
            .expect("detached result"),
        "detached host cannot receive focus"
    );
    document
        .body()
        .expect("body")
        .append_child(&input)
        .expect("attach host");
    document
        .body()
        .expect("body")
        .append_child(&other)
        .expect("attach other");
    input.set_disabled(true);
    assert!(
        !host
            .focus_and_select(to_control(&range).expect("selection"))
            .expect("disabled result"),
        "disabled host cannot receive focus"
    );
    input.set_disabled(false);
    let target = other.clone();
    let listener = Closure::<dyn FnMut(web_sys::Event)>::new(move |_| {
        target.focus().expect("redirect focus");
    });
    input
        .add_event_listener_with_callback("focus", listener.as_ref().unchecked_ref())
        .expect("focus handler");
    assert!(
        !host
            .focus_and_select(to_control(&range).expect("selection"))
            .expect("redirected result"),
        "another editor now owns focus"
    );
    assert_eq!(
        document.active_element().expect("active element"),
        other.clone().unchecked_into::<web_sys::Element>()
    );
    input
        .remove_event_listener_with_callback("focus", listener.as_ref().unchecked_ref())
        .expect("remove handler");
    host.dispose().expect("dispose host");
    input.remove();
    other.remove();
}

#[wasm_bindgen_test]
fn input_focus_in_a_closed_shadow_root_uses_its_actual_editor_owner() {
    let document = web_sys::window()
        .expect("browser")
        .document()
        .expect("document");
    let owner = document.create_element("div").expect("shadow owner");
    let shadow = owner
        .attach_shadow(&web_sys::ShadowRootInit::new(
            web_sys::ShadowRootMode::Closed,
        ))
        .expect("closed shadow root");
    let input: web_sys::HtmlTextAreaElement = document
        .create_element("textarea")
        .expect("textarea")
        .dyn_into()
        .expect("text area");
    input.set_value("A🧪B");
    shadow.append_child(&input).expect("shadow input");
    document
        .body()
        .expect("body")
        .append_child(&owner)
        .expect("attach owner");
    let context =
        serde_json::json!({ "unitId": "shadow-doc", "generation": 1, "modelRevision": 1 });
    let mut host =
        EditorInputHost::new(input.clone().into(), to_control(&context).expect("context"))
            .expect("input host");
    let range =
        serde_json::json!({ "context": context, "start": 1, "end": 3, "direction": "forward" });
    assert!(
        host.focus_and_select(to_control(&range).expect("selection"))
            .expect("shadow selection"),
        "retargeted document focus still belongs to this editor"
    );
    assert_eq!(document.active_element(), Some(owner.clone()));
    assert_eq!(input.selection_start().expect("selection start"), Some(1));
    assert_eq!(input.selection_end().expect("selection end"), Some(3));
    host.dispose().expect("dispose host");
    owner.remove();
}
