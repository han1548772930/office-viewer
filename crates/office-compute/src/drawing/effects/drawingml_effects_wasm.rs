//! Typed control and owned byte output for the Worker effects executor.

use js_sys::Uint8Array;
use office_wasm_bridge::{BoundaryCopyStats, BridgeError, TaskControl, TaskKind};
use serde::{Deserialize, Serialize};
use wasm_bindgen::JsValue;
use wasm_bindgen::prelude::wasm_bindgen;

use crate::ComputeError;
use crate::drawingml_effects::{DRAWINGML_EFFECT_ENGINE, DrawingMLEffectParams, DrawingMLEffects};

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Control {
    context: TaskControl,
    params: DrawingMLEffectParams,
}

fn error(value: ComputeError) -> JsValue {
    office_wasm_bridge::error_to_js(BridgeError::new(value.code, value.message))
}

fn consumed() -> JsValue {
    error(ComputeError::new(
        "COMPUTE_RESULT_CONSUMED",
        "DrawingML effects owner was consumed",
    ))
}

#[wasm_bindgen]
pub struct DrawingMLEffectStepper {
    inner: Option<DrawingMLEffects>,
    context: TaskControl,
    transfer: BoundaryCopyStats,
    width: usize,
    height: usize,
    source_transform: Option<String>,
}

#[wasm_bindgen]
pub fn create_drawingml_effects(
    layers: Uint8Array,
    control: JsValue,
) -> Result<DrawingMLEffectStepper, JsValue> {
    let control: Control = office_wasm_bridge::from_control(control)?;
    control
        .context
        .validate(TaskKind::DrawingmlEffects)
        .map_err(office_wasm_bridge::error_to_js)?;
    let memory = control.params.memory_estimate().map_err(error)?;
    control
        .context
        .budget
        .check_input(memory.input_bytes)
        .map_err(office_wasm_bridge::error_to_js)?;
    control
        .context
        .budget
        .check_output(memory.output_bytes)
        .map_err(office_wasm_bridge::error_to_js)?;
    if layers.length() as usize != memory.input_bytes {
        return Err(error(ComputeError::invalid(
            "DrawingML packed layers length mismatch",
        )));
    }
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    let layers = office_wasm_bridge::copy_bytes_in(
        &layers,
        control.context.budget.max_input_bytes,
        &mut transfer,
    )?;
    let (width, height) = (control.params.width, control.params.height);
    let source_transform = control.params.source_transform.clone();
    let inner = DrawingMLEffects::new(
        layers,
        control.params,
        control.context.budget.max_working_bytes as usize,
    )
    .map_err(error)?;
    Ok(DrawingMLEffectStepper {
        inner: Some(inner),
        context: control.context,
        transfer,
        width,
        height,
        source_transform,
    })
}

#[wasm_bindgen]
impl DrawingMLEffectStepper {
    pub fn step(&mut self, scanlines: u32) -> Result<bool, JsValue> {
        self.inner
            .as_mut()
            .ok_or_else(consumed)?
            .step(scanlines)
            .map_err(error)
    }
    pub fn progress(&self) -> Result<f64, JsValue> {
        Ok(self.inner.as_ref().ok_or_else(consumed)?.progress())
    }
    pub fn finish(&mut self) -> Result<DrawingMLEffectResult, JsValue> {
        let bytes = self
            .inner
            .as_mut()
            .ok_or_else(consumed)?
            .take_result()
            .map_err(error)?;
        self.inner = None;
        Ok(DrawingMLEffectResult {
            bytes,
            context: self.context.clone(),
            transfer: self.transfer.clone(),
            width: self.width,
            height: self.height,
            source_transform: self.source_transform.clone(),
        })
    }
}

#[wasm_bindgen]
pub struct DrawingMLEffectResult {
    bytes: Vec<u8>,
    context: TaskControl,
    transfer: BoundaryCopyStats,
    width: usize,
    height: usize,
    source_transform: Option<String>,
}

#[wasm_bindgen]
impl DrawingMLEffectResult {
    pub fn copy_pixels(&mut self) -> Result<Uint8Array, JsValue> {
        office_wasm_bridge::copy_bytes_out(&self.bytes, &mut self.transfer)
    }
    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'a> {
            context: &'a TaskControl,
            engine_version: &'static str,
            width: usize,
            height: usize,
            byte_length: usize,
            #[serde(skip_serializing_if = "Option::is_none")]
            source_transform: Option<&'a str>,
            transfer: &'a BoundaryCopyStats,
        }
        self.transfer.control_dto_conversions += 1;
        office_wasm_bridge::to_control(&Metadata {
            context: &self.context,
            engine_version: DRAWINGML_EFFECT_ENGINE,
            width: self.width,
            height: self.height,
            byte_length: self.bytes.len(),
            source_transform: self.source_transform.as_deref(),
            transfer: &self.transfer,
        })
    }
}
