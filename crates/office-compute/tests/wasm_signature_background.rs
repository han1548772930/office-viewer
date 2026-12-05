#![cfg(target_arch = "wasm32")]

use js_sys::{Object, Uint8Array, WebAssembly};
use office_wasm_bridge::{CONTROL_VERSION, TaskBudget, TaskControl, TaskKind};
use wasm_bindgen::JsCast;
use wasm_bindgen_test::{wasm_bindgen_test, wasm_bindgen_test_configure};

wasm_bindgen_test_configure!(run_in_dedicated_worker);

/// Deferred binding contract: one bounded input copy, scanline progress,
/// source-transform identity, and an independently owned transferable result.
#[wasm_bindgen_test]
fn signature_pixels_report_their_preparation_and_survive_memory_growth() {
    let context = TaskControl {
        protocol_version: CONTROL_VERSION,
        request_id: "signature-preview".into(),
        unit_id: "signature-document".into(),
        base_revision: 7,
        kind: TaskKind::DrawingmlEffects,
        budget: TaskBudget::default(),
    };
    let parameters = serde_json::json!({
        "context": context,
        "params": { "schemaVersion": 1, "width": 2, "height": 1,
            "shapeWidth": 2, "shapeHeight": 1, "originX": 0, "originY": 0,
            "ratioX": 1, "ratioY": 1, "layerCount": 1,
            "sourceTransform": "signatureWhiteRemoval", "sources": { "owner": 0 }, "fills": {},
            "graph": { "kind": "cont", "attributes": { "type": "tree" }, "children": [] }
        }
    });
    let source = Uint8Array::from(&[140_u8, 140, 140, 255, 255, 255, 255, 255][..]);
    let control = office_wasm_bridge::to_control(&parameters).expect("typed signature control");
    let mut task = office_compute::create_drawingml_effects(source.clone(), control)
        .expect("valid signature pixels must enter the retained kernel");
    source.set_index(0, 0);
    assert!(
        !task.step(1).expect("source scanline must complete"),
        "source preparation is separate from output publication"
    );
    assert!(
        task.finish().is_err(),
        "partial preparation cannot become an output"
    );
    while !task
        .step(1)
        .expect("remaining graph scanlines must complete")
    {}
    let mut result = task.finish().expect("prepared image owns its output");
    assert!(task.step(1).is_err(), "consumed kernel cannot be reused");
    let copied = result.copy_pixels().expect("independent output allocation");
    let memory: WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
    assert!(
        !Object::is(&copied.buffer(), &memory.buffer()),
        "transfer must never expose the WASM linear memory buffer"
    );
    memory.grow(0);
    assert_eq!(
        copied.to_vec(),
        [140, 140, 140, 128, 255, 255, 255, 0],
        "owned output survives growth and the caller's input mutation"
    );
    let metadata: serde_json::Value =
        office_wasm_bridge::from_control(result.metadata().expect("signature result metadata"))
            .expect("typed signature metadata");
    assert_eq!(
        metadata["sourceTransform"], "signatureWhiteRemoval",
        "result identifies the actual preparation"
    );
    assert_eq!(
        metadata["context"]["baseRevision"], 7,
        "source revision survives the boundary"
    );
    assert_eq!(
        metadata["transfer"]["inputCopies"], 1,
        "pixels cross the input boundary once"
    );
    assert_eq!(
        metadata["transfer"]["outputCopies"], 1,
        "transferable pixels require one output copy"
    );
    assert_eq!(
        metadata["transfer"]["inputBytes"], 8,
        "copy accounting uses actual pixel bytes"
    );
    assert_eq!(
        metadata["transfer"]["outputBytes"], 8,
        "copy accounting excludes unused memory"
    );
}
