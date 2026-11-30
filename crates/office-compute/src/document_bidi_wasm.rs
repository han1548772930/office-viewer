use crate::{ComputeError, DocumentBidi, DocumentBidiParams, DocumentBidiResult, DOCUMENT_BIDI_UNICODE_VERSION};
use js_sys::{Uint8Array, Uint16Array, Uint32Array};
use office_wasm_bridge::{BoundaryCopyStats, BridgeError, TaskControl, TaskKind, copy_bytes_in, copy_bytes_out, copy_indices_in,
    error_to_js, from_control, reject_linear_memory_input, to_control};
use serde::{Deserialize, Serialize};
use wasm_bindgen::prelude::*;

fn js_error(error: ComputeError) -> JsValue { error_to_js(BridgeError::new(error.code, error.message)) }
fn consumed() -> JsValue { js_error(ComputeError::new("COMPUTE_RESULT_CONSUMED", "Bidi owner was consumed")) }
#[wasm_bindgen]
extern "C" {
    #[wasm_bindgen(js_name = Uint16Array)] type ReadableTextProbe;
    #[wasm_bindgen(constructor, catch, js_class = "Uint16Array")]
    fn probe_text(buffer: &JsValue, offset: u32, length: u32) -> Result<ReadableTextProbe, JsValue>;
}
pub(crate) fn copy_document_text_units(input: &Uint16Array, maximum: u32, stats: &mut BoundaryCopyStats) -> Result<Vec<u16>, JsValue> {
    reject_linear_memory_input(&input.buffer())?;
    ReadableTextProbe::probe_text(&input.buffer(), 0, 0).map_err(|_| error_to_js(BridgeError::new("WASM_BUFFER_DETACHED", "Text input buffer was detached")))?;
    let bytes = input.length() as usize * 2;
    if bytes > maximum as usize { return Err(js_error(ComputeError::memory())); }
    let mut result = Vec::new(); result.try_reserve_exact(input.length() as usize).map_err(|_| js_error(ComputeError::memory()))?;
    result.resize(input.length() as usize, 0); input.copy_to(&mut result); stats.input(bytes); Ok(result)
}
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct BidiControl { context: TaskControl, params: DocumentBidiParams }
#[wasm_bindgen]
pub struct DocumentBidiStepper { inner: Option<DocumentBidi>, context: TaskControl, transfer: BoundaryCopyStats }
#[wasm_bindgen]
pub fn create_document_bidi(text: Uint16Array, paragraphs: Uint32Array, directions: Uint8Array, control: JsValue) -> Result<DocumentBidiStepper, JsValue> {
    let control: BidiControl = from_control(control)?; control.context.validate(TaskKind::DocumentBidi).map_err(error_to_js)?;
    let memory = control.params.memory_estimate().map_err(js_error)?;
    control.context.budget.check_input(memory.input_bytes).map_err(error_to_js)?;
    control.context.budget.check_output(memory.output_bytes).map_err(error_to_js)?;
    control.context.budget.check_working(memory.estimated_peak_bytes).map_err(error_to_js)?;
    if text.length() as usize != control.params.text_units || paragraphs.length() as usize != control.params.paragraph_count * 2
        || directions.length() as usize != control.params.paragraph_count { return Err(js_error(ComputeError::invalid("Bidi buffer dimensions differ"))); }
    let mut transfer = BoundaryCopyStats { control_dto_conversions: 1, ..Default::default() };
    let text = copy_document_text_units(&text, control.context.budget.max_input_bytes, &mut transfer)?;
    let paragraphs = copy_indices_in(&paragraphs, control.context.budget.max_input_bytes, &mut transfer)?;
    let directions = copy_bytes_in(&directions, control.context.budget.max_input_bytes, &mut transfer)?;
    let inner = DocumentBidi::new(text, paragraphs, directions, control.params, control.context.budget.max_working_bytes as usize).map_err(js_error)?;
    Ok(DocumentBidiStepper { inner: Some(inner), context: control.context, transfer })
}
#[wasm_bindgen]
impl DocumentBidiStepper {
    pub fn step(&mut self, budget: u32) -> Result<bool, JsValue> { self.inner.as_mut().ok_or_else(consumed)?.step(budget).map_err(js_error) }
    pub fn progress(&self) -> Result<f64, JsValue> { Ok(self.inner.as_ref().ok_or_else(consumed)?.progress()) }
    pub fn finish(&mut self) -> Result<DocumentBidiOwnedResult, JsValue> {
        let result = self.inner.as_mut().ok_or_else(consumed)?.take_result().map_err(js_error)?; self.inner = None;
        Ok(DocumentBidiOwnedResult { result, context: self.context.clone(), transfer: self.transfer.clone() })
    }
}
#[wasm_bindgen]
pub struct DocumentBidiOwnedResult { result: DocumentBidiResult, context: TaskControl, transfer: BoundaryCopyStats }
#[wasm_bindgen]
impl DocumentBidiOwnedResult {
    pub fn copy_levels(&mut self) -> Result<Uint8Array, JsValue> { copy_bytes_out(&self.result.levels, &mut self.transfer) }
    pub fn copy_base_levels(&mut self) -> Result<Uint8Array, JsValue> { copy_bytes_out(&self.result.base_levels, &mut self.transfer) }
    pub fn copy_paragraph_levels(&mut self) -> Result<Uint8Array, JsValue> { copy_bytes_out(&self.result.paragraph_levels, &mut self.transfer) }
    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'a> { context: &'a TaskControl, unicode_version: &'static str, text_units: usize, paragraph_count: usize, byte_length: usize, transfer: &'a BoundaryCopyStats }
        self.transfer.control_dto_conversions += 1;
        to_control(&Metadata { context: &self.context, unicode_version: DOCUMENT_BIDI_UNICODE_VERSION, text_units: self.result.levels.len(),
            paragraph_count: self.result.paragraph_levels.len(), byte_length: self.result.levels.len() + self.result.base_levels.len() + self.result.paragraph_levels.len(), transfer: &self.transfer })
    }
}

#[cfg(test)]
mod browser_tests {
    use super::*;
    use wasm_bindgen::JsCast;
    use wasm_bindgen_test::*;
    wasm_bindgen_test_configure!(run_in_browser);
    #[wasm_bindgen_test]
    fn copied_utf16_levels_survive_memory_growth_and_owner_release() {
        let units: Vec<_> = "אב\u{1E900}".encode_utf16().collect();
        let context = TaskControl { protocol_version: office_wasm_bridge::CONTROL_VERSION, request_id: "bidi-output".into(),
            unit_id: "doc".into(), base_revision: 1, kind: TaskKind::DocumentBidi, budget: Default::default() };
        let params = DocumentBidiParams { unicode_version: "17.0.0".into(), text_units: units.len(), paragraph_count: 1 };
        let control = to_control(&serde_json::json!({ "context": context, "params": params })).unwrap();
        let mut job = create_document_bidi(Uint16Array::from(units.as_slice()), Uint32Array::from(&[0, units.len() as u32][..]), Uint8Array::from(&[0][..]), control).unwrap();
        assert!(job.step(1).unwrap()); let mut owner = job.finish().unwrap(); let levels = owner.copy_levels().unwrap();
        let memory: js_sys::WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
        assert!(!js_sys::Object::is(&levels.buffer(), &memory.buffer())); memory.grow(1);
        drop(owner); drop(job); assert_eq!(levels.length() as usize, units.len()); assert_eq!(levels.get_index(0), 1);
    }
}
