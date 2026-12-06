//! Wipes a secret before returning its managed ingress buffer to the WASM pool.
use office_wasm_bridge::{BoundaryCopyStats, RetainedBuffer};
use wasm_bindgen::JsValue;

pub(crate) struct SecretInput {
    bytes: RetainedBuffer<u8>,
}
impl SecretInput {
    pub fn copy(
        input: &js_sys::Uint8Array,
        maximum: u32,
        transfer: &mut BoundaryCopyStats,
    ) -> Result<Self, JsValue> {
        Ok(Self {
            bytes: office_wasm_bridge::copy_bytes_in(input, maximum, transfer)?,
        })
    }
    pub fn as_bytes(&self) -> &[u8] {
        self.bytes.as_slice()
    }
}
impl Drop for SecretInput {
    fn drop(&mut self) {
        use zeroize::Zeroize;
        self.bytes.as_mut_slice().zeroize();
    }
}
