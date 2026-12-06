//! PFX input and secret ownership are confined to the signature Worker.
use office_io_common::office_signature_pkcs12;
use office_io_common::office_signature_pkcs12::Pkcs12Material;
use office_io_common::office_signature_private_key::MAX_PASSWORD_BYTES;
use office_wasm_bridge::{BoundaryCopyStats, TaskControl, TaskKind};
use serde::Serialize;
use wasm_bindgen::JsValue;
use wasm_bindgen::prelude::wasm_bindgen;
use zeroize::Zeroizing;

#[wasm_bindgen]
pub struct SignaturePkcs12 {
    context: TaskControl,
    material: Pkcs12Material,
    transfer: BoundaryCopyStats,
}
#[wasm_bindgen]
impl SignaturePkcs12 {
    pub fn copy_key(&mut self, index: usize) -> Result<js_sys::Uint8Array, JsValue> {
        let bytes = self
            .material
            .key(index)
            .ok_or_else(|| failure("SIGNATURE_INVALID_KEY: key index is out of range".into()))?;
        self.context
            .budget
            .check_output(bytes.len())
            .map_err(office_wasm_bridge::error_to_js)?;
        office_wasm_bridge::copy_bytes_out(bytes, &mut self.transfer)
    }
    pub fn copy_certificate(&mut self, index: usize) -> Result<js_sys::Uint8Array, JsValue> {
        let bytes = self.material.certificates().get(index).ok_or_else(|| {
            failure("SIGNATURE_INVALID_CERTIFICATE: certificate index is out of range".into())
        })?;
        self.context
            .budget
            .check_output(bytes.len())
            .map_err(office_wasm_bridge::error_to_js)?;
        office_wasm_bridge::copy_bytes_out(bytes, &mut self.transfer)
    }
    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'a> {
            context: &'a TaskControl,
            key_names: &'a [String],
            certificate_lengths: Vec<usize>,
            mac_verified: bool,
            working_bytes: usize,
            transfer: &'a BoundaryCopyStats,
        }
        self.transfer.control_dto_conversions += 1;
        office_wasm_bridge::to_control(&Metadata {
            context: &self.context,
            key_names: self.material.names(),
            certificate_lengths: self.material.certificates().iter().map(Vec::len).collect(),
            mac_verified: self.material.mac_verified(),
            working_bytes: self.material.working_bytes(),
            transfer: &self.transfer,
        })
    }
}
fn failure(message: String) -> JsValue {
    let (code, detail) = message
        .split_once(':')
        .unwrap_or(("SIGNATURE_INVALID_PFX", &message));
    office_wasm_bridge::error_to_js(office_wasm_bridge::BridgeError::new(code, detail.trim()))
}

#[wasm_bindgen]
pub async fn decode_signature_pkcs12(
    input: js_sys::Uint8Array,
    password: js_sys::Uint8Array,
    control: JsValue,
) -> Result<SignaturePkcs12, JsValue> {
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
    let input = Zeroizing::new(office_wasm_bridge::copy_bytes_in(
        &input,
        office_signature_pkcs12::MAX_PFX_BYTES,
        &mut transfer,
    )?);
    let secret = Zeroizing::new(office_wasm_bridge::copy_bytes_in(
        &password,
        MAX_PASSWORD_BYTES,
        &mut transfer,
    )?);
    office_wasm_bridge::yield_to_browser().await?;
    let available = context
        .budget
        .max_working_bytes
        .saturating_sub(size.saturating_mul(2));
    let material = office_signature_pkcs12::decode(&input, &secret, available).map_err(failure)?;
    Ok(SignaturePkcs12 {
        context,
        material,
        transfer,
    })
}

#[cfg(test)]
#[path = "signature_pkcs12_wasm_tests.rs"]
mod tests;
