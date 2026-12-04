//! Owned, bounded Office password task. One byte input copy and one digest
//! output copy are measured; no WASM linear memory leaves this adapter.

use js_sys::Uint8Array;
use office_wasm_bridge::{BoundaryCopyStats, BridgeError, TaskControl, TaskKind};
use serde::{Deserialize, Serialize};
use wasm_bindgen::prelude::{JsValue, wasm_bindgen};

use crate::ComputeError;
use crate::office_password::{OfficePassword, Params};

fn error(value: ComputeError) -> JsValue {
    office_wasm_bridge::error_to_js(BridgeError::new(value.code, value.message))
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Control {
    context: TaskControl,
    params: Params,
}

#[wasm_bindgen]
pub struct OfficePasswordOwner {
    inner: Option<OfficePassword>,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}

#[wasm_bindgen]
pub fn create_office_password(
    input: Uint8Array,
    control: JsValue,
) -> Result<OfficePasswordOwner, JsValue> {
    let control: Control = office_wasm_bridge::from_control(control)?;
    control
        .context
        .validate(TaskKind::OfficePassword)
        .map_err(office_wasm_bridge::error_to_js)?;
    control
        .context
        .budget
        .check_input(input.length() as usize)
        .map_err(office_wasm_bridge::error_to_js)?;
    control
        .context
        .budget
        .check_output(64)
        .map_err(office_wasm_bridge::error_to_js)?;
    control
        .context
        .budget
        .check_working(65536)
        .map_err(office_wasm_bridge::error_to_js)?;
    if input.length() > 766 {
        return Err(error(ComputeError::invalid(
            "Password input exceeds budget",
        )));
    }
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    let mut bytes = office_wasm_bridge::copy_bytes_in(
        &input,
        control.context.budget.max_input_bytes,
        &mut transfer,
    )?;
    let inner = OfficePassword::new(&bytes, control.params);
    bytes.fill(0);
    Ok(OfficePasswordOwner {
        inner: Some(inner.map_err(error)?),
        context: control.context,
        transfer,
    })
}

#[wasm_bindgen]
impl OfficePasswordOwner {
    pub fn step(&mut self, budget: u32) -> Result<bool, JsValue> {
        self.inner
            .as_mut()
            .ok_or_else(|| error(ComputeError::invalid("Password owner consumed")))?
            .step(budget)
            .map_err(error)
    }
    pub fn progress(&self) -> f64 {
        self.inner.as_ref().map_or(1.0, OfficePassword::progress)
    }
    pub fn finish(&mut self) -> Result<OfficePasswordResult, JsValue> {
        self.inner
            .as_ref()
            .ok_or_else(|| error(ComputeError::invalid("Password owner consumed")))?
            .result()
            .map_err(error)?;
        Ok(OfficePasswordResult {
            inner: self.inner.take().expect("owner checked above"),
            context: self.context.clone(),
            transfer: self.transfer.clone(),
        })
    }
}

#[wasm_bindgen]
pub struct OfficePasswordResult {
    inner: OfficePassword,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}

#[wasm_bindgen]
impl OfficePasswordResult {
    pub fn copy_hash(&mut self) -> Result<Uint8Array, JsValue> {
        office_wasm_bridge::copy_bytes_out(self.inner.result().map_err(error)?, &mut self.transfer)
    }
    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'a> {
            context: &'a TaskControl,
            byte_length: usize,
            transfer: &'a BoundaryCopyStats,
        }
        self.transfer.control_dto_conversions += 1;
        office_wasm_bridge::to_control(&Metadata {
            context: &self.context,
            byte_length: self.inner.result().map_err(error)?.len(),
            transfer: &self.transfer,
        })
    }
}
