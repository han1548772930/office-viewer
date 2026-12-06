//! Retained, wiping private-key owner; no secret is serialized into a DTO.
use crate::signature_secret_input::SecretInput;
use office_io_common::office_signature_private_key;
use office_io_common::office_signature_private_key::PrivateKeyMaterial;
use office_wasm_bridge::{BoundaryCopyStats, TaskControl, TaskKind};
use serde::Serialize;
use wasm_bindgen::JsValue;
use wasm_bindgen::prelude::wasm_bindgen;

#[wasm_bindgen]
pub struct SignaturePrivateKey {
    context: TaskControl,
    material: PrivateKeyMaterial,
    transfer: BoundaryCopyStats,
}
#[wasm_bindgen]
impl SignaturePrivateKey {
    pub fn copy_key(&mut self) -> Result<js_sys::Uint8Array, JsValue> {
        self.context
            .budget
            .check_output(self.material.as_bytes().len())
            .map_err(office_wasm_bridge::error_to_js)?;
        office_wasm_bridge::copy_bytes_out(self.material.as_bytes(), &mut self.transfer)
    }
    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'a> {
            context: &'a TaskControl,
            byte_length: usize,
            encrypted: bool,
            working_bytes: usize,
            transfer: &'a BoundaryCopyStats,
        }
        self.transfer.control_dto_conversions += 1;
        office_wasm_bridge::to_control(&Metadata {
            context: &self.context,
            byte_length: self.material.as_bytes().len(),
            encrypted: self.material.encrypted(),
            working_bytes: self.material.working_bytes(),
            transfer: &self.transfer,
        })
    }
}

#[wasm_bindgen]
pub async fn decode_signature_private_key(
    input: js_sys::Uint8Array,
    password: js_sys::Uint8Array,
    control: JsValue,
) -> Result<SignaturePrivateKey, JsValue> {
    let context: TaskControl = office_wasm_bridge::from_control(control)?;
    context
        .validate(TaskKind::OfficeSignature)
        .map_err(office_wasm_bridge::error_to_js)?;
    let size = input.length() as usize + password.length() as usize;
    context
        .budget
        .check_input(size)
        .map_err(office_wasm_bridge::error_to_js)?;
    context
        .budget
        .check_working(size.saturating_mul(3))
        .map_err(office_wasm_bridge::error_to_js)?;
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    let key = SecretInput::copy(
        &input,
        office_signature_private_key::MAX_KEY_BYTES as u32,
        &mut transfer,
    )?;
    let secret = SecretInput::copy(
        &password,
        office_signature_private_key::MAX_PASSWORD_BYTES as u32,
        &mut transfer,
    )?;
    office_wasm_bridge::yield_to_browser().await?;
    let available =
        (context.budget.max_working_bytes as usize).saturating_sub(size.saturating_mul(2));
    let material =
        office_signature_private_key::decode(key.as_bytes(), secret.as_bytes(), available)
            .map_err(|message| {
                let (code, detail) = message
                    .split_once(':')
                    .unwrap_or(("SIGNATURE_INVALID_KEY", &message));
                office_wasm_bridge::error_to_js(office_wasm_bridge::BridgeError::new(
                    code,
                    detail.trim(),
                ))
            })?;
    Ok(SignaturePrivateKey {
        context,
        material,
        transfer,
    })
}
