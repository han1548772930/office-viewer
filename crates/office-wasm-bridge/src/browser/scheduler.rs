use crate::BridgeError;
use js_sys::{Function, Promise};
use wasm_bindgen::closure::Closure;
use wasm_bindgen::prelude::wasm_bindgen;
use wasm_bindgen::{JsCast, JsValue};
use wasm_bindgen_futures::JsFuture;
use web_sys::{MessageChannel, Window, WorkerGlobalScope};

struct ScheduledMessage {
    channel: MessageChannel,
    _callback: Closure<dyn FnMut()>,
}

impl ScheduledMessage {
    fn new(resolve: &Function) -> Result<Self, JsValue> {
        let channel = MessageChannel::new()?;
        let resolve = resolve.clone();
        let callback = Closure::new(move || {
            let _ = resolve.call0(&JsValue::UNDEFINED);
        });
        channel
            .port1()
            .set_onmessage(Some(callback.as_ref().unchecked_ref()));
        channel.port1().start();
        let scheduled = Self {
            channel,
            _callback: callback,
        };
        scheduled.channel.port2().post_message(&JsValue::NULL)?;
        Ok(scheduled)
    }
}

impl Drop for ScheduledMessage {
    fn drop(&mut self) {
        self.channel.port1().set_onmessage(None);
        self.channel.port1().close();
        self.channel.port2().close();
    }
}

enum ScheduledTask {
    Message { _message: ScheduledMessage },
    Timer { _timer: ScheduledTimer },
}

enum TimerTarget {
    Window(Window),
    Worker(WorkerGlobalScope),
}

impl TimerTarget {
    fn current() -> Result<Self, JsValue> {
        if let Some(window) = web_sys::window() {
            return Ok(Self::Window(window));
        }
        js_sys::global()
            .dyn_into::<WorkerGlobalScope>()
            .map(Self::Worker)
            .map_err(|_| {
                crate::error_to_js(BridgeError::new(
                    "WASM_PLATFORM_UNAVAILABLE",
                    "This task requires a browser or Worker timer",
                ))
            })
    }

    fn schedule(&self, callback: &Function) -> Result<i32, JsValue> {
        match self {
            Self::Window(target) => {
                target.set_timeout_with_callback_and_timeout_and_arguments_0(callback, 0)
            }
            Self::Worker(target) => {
                target.set_timeout_with_callback_and_timeout_and_arguments_0(callback, 0)
            }
        }
    }

    fn clear(&self, handle: i32) {
        match self {
            Self::Window(target) => target.clear_timeout_with_handle(handle),
            Self::Worker(target) => target.clear_timeout_with_handle(handle),
        }
    }
}

struct ScheduledTimer {
    target: TimerTarget,
    handle: i32,
    // The callback remains valid until the future completes or is dropped.
    _callback: Closure<dyn FnMut()>,
}

impl Drop for ScheduledTimer {
    fn drop(&mut self) {
        self.target.clear(self.handle);
    }
}

/// A macro task, allowing ordinary Worker cancel messages to run. Message
/// channels avoid nested timers' minimum delay while retaining a timer fallback.
/// This does not interrupt synchronous parser/writer calls; those are cancelled
/// by terminating their Worker. All callbacks and ports have scoped ownership.
pub async fn yield_to_browser() -> Result<(), JsValue> {
    let mut scheduled = None;
    let promise = Promise::new(&mut |resolve, reject| {
        if let Ok(message) = ScheduledMessage::new(&resolve) {
            scheduled = Some(ScheduledTask::Message { _message: message });
            return;
        }
        let target = match TimerTarget::current() {
            Ok(target) => target,
            Err(error) => {
                let _ = reject.call1(&JsValue::UNDEFINED, &error);
                return;
            }
        };
        let callback = Closure::new(move || {
            let _ = resolve.call0(&JsValue::UNDEFINED);
        });
        match target.schedule(callback.as_ref().unchecked_ref()) {
            Ok(handle) => {
                scheduled = Some(ScheduledTask::Timer {
                    _timer: ScheduledTimer {
                        target,
                        handle,
                        _callback: callback,
                    },
                });
            }
            Err(error) => {
                let _ = reject.call1(&JsValue::UNDEFINED, &error);
            }
        }
    });
    let outcome = JsFuture::from(promise).await;
    drop(scheduled);
    outcome.map(|_| ())
}

#[wasm_bindgen]
/// JavaScript entry point for the scoped browser/Worker macro-task scheduler.
pub async fn office_wasm_yield() -> Result<(), JsValue> {
    yield_to_browser().await
}
