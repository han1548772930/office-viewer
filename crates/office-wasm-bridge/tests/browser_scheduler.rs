#![cfg(target_arch = "wasm32")]

use js_sys::{Function, Reflect};
use std::future::Future;
use std::task::{Context, Poll, Waker};
use wasm_bindgen::JsValue;
use wasm_bindgen::prelude::wasm_bindgen;
use wasm_bindgen_test::{wasm_bindgen_test, wasm_bindgen_test_configure};

wasm_bindgen_test_configure!(run_in_browser);

#[wasm_bindgen(inline_js = r#"
export function observeChannels() {
    const NativeChannel = globalThis.MessageChannel;
    const state = { created: 0, closed: 0 };
    globalThis.MessageChannel = class extends NativeChannel {
        constructor() {
            super(); state.created++;
            for (const port of [this.port1, this.port2]) {
                const close = port.close.bind(port);
                port.close = () => { state.closed++; close(); };
            }
        }
    };
    state.restore = () => { globalThis.MessageChannel = NativeChannel; };
    return state;
}
export function disableChannels() {
    const NativeChannel = globalThis.MessageChannel;
    globalThis.MessageChannel = class { constructor() { throw new Error('Unavailable channel'); } };
    return () => { globalThis.MessageChannel = NativeChannel; };
}
"#)]
extern "C" {
    #[wasm_bindgen(js_name = observeChannels)]
    fn observe_channels() -> JsValue;
    #[wasm_bindgen(js_name = disableChannels)]
    fn disable_channels() -> Function;
}

fn counter(state: &JsValue, key: &str) -> f64 {
    Reflect::get(state, &JsValue::from_str(key))
        .expect("scheduler counter must be readable")
        .as_f64()
        .expect("scheduler counter must be numeric")
}

fn restore(state: &JsValue) {
    let restore: Function = Reflect::get(state, &JsValue::from_str("restore"))
        .expect("monitor must retain its restoration callback")
        .into();
    restore
        .call0(&JsValue::UNDEFINED)
        .expect("channel monitor must restore the native host");
}

#[wasm_bindgen_test(async)]
async fn completed_yields_close_both_ports_after_each_macro_task() {
    let state = observe_channels();
    let mut outcomes = Vec::new();
    for _ in 0..3 {
        outcomes.push(office_wasm_bridge::yield_to_browser().await);
    }
    restore(&state);
    assert!(
        outcomes.iter().all(Result::is_ok),
        "each scheduled task must complete"
    );
    assert_eq!(
        counter(&state, "created"),
        3.0,
        "each yield must own an independent channel"
    );
    assert_eq!(
        counter(&state, "closed"),
        6.0,
        "completed yields must release both ports"
    );
}

#[wasm_bindgen_test(async)]
async fn dropping_an_incomplete_future_closes_ports_before_releasing_its_callback() {
    let state = observe_channels();
    let mut future = Box::pin(office_wasm_bridge::yield_to_browser());
    let pending = matches!(
        future
            .as_mut()
            .poll(&mut Context::from_waker(Waker::noop())),
        Poll::Pending
    );
    drop(future);
    restore(&state);
    assert!(
        pending,
        "a yield must return control to the browser event loop"
    );
    assert_eq!(
        counter(&state, "created"),
        1.0,
        "polling must create one owned channel"
    );
    assert_eq!(
        counter(&state, "closed"),
        2.0,
        "dropping must close both ports immediately"
    );
    office_wasm_bridge::yield_to_browser()
        .await
        .expect("later tasks must remain usable");
}

#[wasm_bindgen_test(async)]
async fn unavailable_message_channels_use_the_browser_timer_fallback() {
    let restore = disable_channels();
    let outcome = office_wasm_bridge::yield_to_browser().await;
    restore
        .call0(&JsValue::UNDEFINED)
        .expect("fallback test must restore the native host");
    assert!(
        outcome.is_ok(),
        "a missing MessageChannel must retain timer-based yielding"
    );
}
