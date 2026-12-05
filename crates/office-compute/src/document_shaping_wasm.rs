use crate::{
    ComputeError, DOCUMENT_SHAPING_ENGINE_VERSION, DocumentShaping, DocumentShapingParams,
    DocumentShapingResult,
};
use js_sys::{Float64Array, Uint8Array, Uint16Array, Uint32Array};
use office_wasm_bridge::{
    BoundaryCopyStats, BridgeError, TaskControl, TaskKind, copy_bytes_in, copy_bytes_out,
    copy_indices_in, copy_indices_out, copy_numbers_out, copy_text_units_in, error_to_js,
    from_control, to_control,
};
use serde::{Deserialize, Serialize};
use wasm_bindgen::prelude::*;
fn js_error(error: ComputeError) -> JsValue {
    error_to_js(BridgeError::new(error.code, error.message))
}
fn consumed() -> JsValue {
    js_error(ComputeError::new(
        "COMPUTE_RESULT_CONSUMED",
        "Shaping owner was consumed",
    ))
}
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct ShapingControl {
    context: TaskControl,
    params: DocumentShapingParams,
}
#[wasm_bindgen]
pub struct DocumentShapingStepper {
    inner: Option<DocumentShaping>,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}
#[wasm_bindgen]
pub fn create_document_shaping(
    text: Uint16Array,
    segments: Uint32Array,
    font_bytes: Uint8Array,
    control: JsValue,
) -> Result<DocumentShapingStepper, JsValue> {
    create_shaping(text, segments, font_bytes, control, false)
}

#[wasm_bindgen]
pub fn create_document_shaping_batch(
    text: Uint16Array,
    segments: Uint32Array,
    font_bytes: Uint8Array,
    control: JsValue,
) -> Result<DocumentShapingStepper, JsValue> {
    create_shaping(text, segments, font_bytes, control, true)
}

fn create_shaping(
    text: Uint16Array,
    segments: Uint32Array,
    font_bytes: Uint8Array,
    control: JsValue,
    isolated_contexts: bool,
) -> Result<DocumentShapingStepper, JsValue> {
    let control: ShapingControl = from_control(control)?;
    control
        .context
        .validate(TaskKind::DocumentShaping)
        .map_err(error_to_js)?;
    let memory = control.params.memory_estimate().map_err(js_error)?;
    control
        .context
        .budget
        .check_input(memory.input_bytes)
        .map_err(error_to_js)?;
    control
        .context
        .budget
        .check_output(memory.output_bytes)
        .map_err(error_to_js)?;
    control
        .context
        .budget
        .check_working(memory.estimated_peak_bytes)
        .map_err(error_to_js)?;
    if control.params.isolated_contexts != isolated_contexts
        || text.length() as usize != control.params.text_units
        || segments.length() as usize
            != control.params.segment_count * control.params.segment_stride()
        || font_bytes.length() as usize != control.params.font_bytes_length
    {
        return Err(js_error(ComputeError::invalid(
            "Shaping input length mismatch",
        )));
    }
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    let text = copy_text_units_in(&text, control.context.budget.max_input_bytes, &mut transfer)?;
    let segments = copy_indices_in(
        &segments,
        control.context.budget.max_input_bytes,
        &mut transfer,
    )?;
    let font_bytes = copy_bytes_in(
        &font_bytes,
        control.context.budget.max_input_bytes,
        &mut transfer,
    )?;
    let inner = DocumentShaping::new(
        text,
        segments,
        font_bytes,
        control.params,
        control.context.budget.max_working_bytes as usize,
        control.context.budget.max_output_bytes as usize,
    )
    .map_err(js_error)?;
    Ok(DocumentShapingStepper {
        inner: Some(inner),
        context: control.context,
        transfer,
    })
}
#[wasm_bindgen]
impl DocumentShapingStepper {
    pub fn step(&mut self, budget: u32) -> Result<bool, JsValue> {
        self.inner
            .as_mut()
            .ok_or_else(consumed)?
            .step(budget)
            .map_err(js_error)
    }
    pub fn progress(&self) -> Result<f64, JsValue> {
        Ok(self.inner.as_ref().ok_or_else(consumed)?.progress())
    }
    pub fn finish(&mut self) -> Result<DocumentShapingOwnedResult, JsValue> {
        let result = self
            .inner
            .as_mut()
            .ok_or_else(consumed)?
            .take_result()
            .map_err(js_error)?;
        self.inner = None;
        Ok(DocumentShapingOwnedResult {
            result,
            context: self.context.clone(),
            transfer: self.transfer.clone(),
        })
    }
}
#[wasm_bindgen]
pub struct DocumentShapingOwnedResult {
    result: DocumentShapingResult,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}
#[wasm_bindgen]
impl DocumentShapingOwnedResult {
    pub fn copy_glyphs(&mut self) -> Result<Uint32Array, JsValue> {
        copy_indices_out(&self.result.glyphs, &mut self.transfer)
    }
    pub fn copy_positions(&mut self) -> Result<Float64Array, JsValue> {
        copy_numbers_out(&self.result.positions, &mut self.transfer)
    }
    pub fn copy_path_offsets(&mut self) -> Result<Uint32Array, JsValue> {
        copy_indices_out(&self.result.path_offsets, &mut self.transfer)
    }
    pub fn copy_path_commands(&mut self) -> Result<Uint8Array, JsValue> {
        copy_bytes_out(&self.result.path_commands, &mut self.transfer)
    }
    pub fn copy_path_coordinates(&mut self) -> Result<Float64Array, JsValue> {
        copy_numbers_out(&self.result.path_coordinates, &mut self.transfer)
    }
    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'a> {
            context: &'a TaskControl,
            engine_version: &'static str,
            glyph_count: usize,
            path_count: usize,
            command_count: usize,
            byte_length: usize,
            missing_glyphs: usize,
            missing_outlines: usize,
            ascender: f64,
            descender: f64,
            line_gap: f64,
            transfer: &'a BoundaryCopyStats,
        }
        self.transfer.control_dto_conversions += 1;
        to_control(&Metadata {
            context: &self.context,
            engine_version: DOCUMENT_SHAPING_ENGINE_VERSION,
            glyph_count: self.result.glyphs.len() / 5,
            path_count: self.result.path_offsets.len() - 1,
            command_count: self.result.path_commands.len(),
            byte_length: self.result.byte_length(),
            missing_glyphs: self.result.missing_glyphs,
            missing_outlines: self.result.missing_outlines,
            ascender: self.result.ascender,
            descender: self.result.descender,
            line_gap: self.result.line_gap,
            transfer: &self.transfer,
        })
    }
}
