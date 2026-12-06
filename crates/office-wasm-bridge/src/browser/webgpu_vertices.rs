//! Synchronous vertex construction for the browser WebGPU rendering host.

use crate::BridgeError;
use crate::retained_buffer::RetainedBuffer;
use js_sys::Float32Array;
use std::collections::TryReserveError;
use wasm_bindgen::JsValue;
use wasm_bindgen::prelude::wasm_bindgen;

const PRIMITIVES_PER_BATCH: usize = 256;
const PRIMITIVE_STRIDE: usize = 21;
const VERTEX_STRIDE: usize = 8;
const MAX_VERTEX_BYTES: usize = 64 * 1024 * 1024;
const QUAD_INDICES: [usize; 6] = [0, 1, 2, 0, 2, 3];
const TRIANGLE_INDICES: [usize; 3] = [0, 1, 2];

#[wasm_bindgen]
extern "C" {
    #[wasm_bindgen(js_name = GPUQueue)]
    pub type GpuQueue;

    #[wasm_bindgen(method, structural, catch, js_name = writeBuffer)]
    fn write_buffer(
        this: &GpuQueue,
        buffer: &JsValue,
        byte_offset: u32,
        data: &Float32Array,
    ) -> Result<(), JsValue>;
}

/// Retains one bounded staging batch and the expanded WebGPU vertices per surface.
#[wasm_bindgen]
pub struct WebGpuVertexBuffer {
    commands: RetainedBuffer<f64>,
    vertices: Vec<f32>,
}

#[wasm_bindgen]
impl WebGpuVertexBuffer {
    /// Creates the staging owner through the shared bounded buffer allocator.
    #[wasm_bindgen(constructor)]
    pub fn new() -> Result<WebGpuVertexBuffer, JsValue> {
        let len = PRIMITIVES_PER_BATCH * PRIMITIVE_STRIDE;
        let commands =
            RetainedBuffer::try_zeroed(len, len * size_of::<f64>()).map_err(crate::error_to_js)?;
        Ok(Self {
            commands,
            vertices: Vec::new(),
        })
    }

    /// The host writes this region synchronously, refreshing its memory view
    /// after every call that may allocate. The region belongs to this owner.
    pub fn staging_ptr(&mut self) -> usize {
        self.commands.as_mut_ptr() as usize
    }

    /// Number of writable f64 elements, valid while this owner is live.
    pub fn staging_len(&self) -> usize {
        self.commands.len()
    }

    /// Starts a new frame, retaining bounded vertex capacity for this surface.
    pub fn reset(&mut self) {
        self.vertices.clear();
    }

    /// Expands a complete staging batch; invalid input leaves existing vertices intact.
    pub fn append(&mut self, count: usize, width: f64, height: f64) -> Result<(), JsValue> {
        if count > PRIMITIVES_PER_BATCH
            || !width.is_finite()
            || !height.is_finite()
            || width <= 0.0
            || height <= 0.0
        {
            return Err(js_sys::RangeError::new("Invalid WebGPU vertex batch").into());
        }
        let entries = self.commands[..count * PRIMITIVE_STRIDE].chunks_exact(PRIMITIVE_STRIDE);
        let mut extra = 0;
        // Cloning this slice iterator copies only its cursor, never the commands.
        for entry in entries.clone() {
            extra += indices(entry[0])?.len() * VERTEX_STRIDE;
        }
        let maximum = MAX_VERTEX_BYTES / size_of::<f32>();
        let len = self.vertices.len();
        let needed = checked_vertex_len(len, extra)?;
        if needed > self.vertices.capacity() {
            let capacity = needed.next_power_of_two().min(maximum);
            self.vertices
                .try_reserve_exact(capacity - len)
                .map_err(allocation_error)?;
        }
        for entry in entries {
            let rgba = [
                entry[17] as f32,
                entry[18] as f32,
                entry[19] as f32,
                entry[20] as f32,
            ];
            for &index in indices(entry[0])? {
                let start = 1 + index * 4;
                self.vertices.extend_from_slice(&[
                    (entry[start] / width * 2.0 - 1.0) as f32,
                    (1.0 - entry[start + 1] / height * 2.0) as f32,
                    entry[start + 2] as f32,
                    entry[start + 3] as f32,
                    rgba[0],
                    rgba[1],
                    rgba[2],
                    rgba[3],
                ]);
            }
        }
        Ok(())
    }

    /// Bytes uploaded by the current frame; GPU upload is a separate copy boundary.
    pub fn byte_length(&self) -> usize {
        self.vertices.len() * size_of::<f32>()
    }

    /// Actual retained staging and vertex capacity, excluding JS/GPU resources.
    pub fn retained_bytes(&self) -> usize {
        self.commands.len() * size_of::<f64>() + self.vertices.capacity() * size_of::<f32>()
    }

    /// Called synchronously with the native queue belonging to the surface.
    /// The queue must consume the view immediately, without retaining it or
    /// re-entering this WASM instance. No view may survive upload or owner free.
    pub fn upload(&self, queue: &GpuQueue, buffer: &JsValue) -> Result<(), JsValue> {
        // SAFETY: the browser's native writeBuffer synchronously consumes the
        // view. The host supplies its own real GPUQueue and the view neither
        // escapes this call nor overlaps any allocating Rust operation.
        let view = unsafe { Float32Array::view(&self.vertices) };
        queue.write_buffer(buffer, 0, &view)
    }
}

fn checked_vertex_len(len: usize, extra: usize) -> Result<usize, JsValue> {
    len.checked_add(extra)
        .filter(|needed| *needed <= MAX_VERTEX_BYTES / size_of::<f32>())
        .ok_or_else(|| {
            crate::error_to_js(BridgeError::new(
                "WASM_MEMORY_LIMIT",
                "WebGPU vertex budget exceeded",
            ))
        })
}

fn indices(points: f64) -> Result<&'static [usize], JsValue> {
    match points {
        3.0 => Ok(&TRIANGLE_INDICES),
        4.0 => Ok(&QUAD_INDICES),
        _ => Err(js_sys::RangeError::new("Invalid WebGPU primitive").into()),
    }
}

fn allocation_error(_: TryReserveError) -> JsValue {
    crate::error_to_js(BridgeError::new(
        "WASM_MEMORY_LIMIT",
        "Could not allocate the WebGPU vertex buffer",
    ))
}

#[cfg(test)]
mod tests {
    use super::{MAX_VERTEX_BYTES, WebGpuVertexBuffer};
    use js_sys::{Float64Array, WebAssembly};
    use wasm_bindgen::JsCast;
    use wasm_bindgen_test::wasm_bindgen_test;

    #[wasm_bindgen_test]
    fn expands_quad_and_reuses_vertex_allocation_after_reset() {
        let mut owner = WebGpuVertexBuffer::new().expect("vertex buffer allocation");
        owner.commands[..21].copy_from_slice(&[
            4.0, 0.0, 0.0, 0.0, 0.0, 400.0, 0.0, 1.0, 0.0, 400.0, 200.0, 1.0, 1.0, 0.0, 200.0, 0.0,
            1.0, 0.25, 0.5, 0.75, 1.0,
        ]);
        owner.append(1, 400.0, 200.0).expect("quad expansion");
        assert_eq!(owner.vertices.len(), 48);
        assert_eq!(owner.vertices[0..8], [-1., 1., 0., 0., 0.25, 0.5, 0.75, 1.]);
        assert_eq!(owner.vertices[40..44], [-1., -1., 0., 1.]);
        let capacity = owner.vertices.capacity();
        owner.reset();
        owner.commands[0] = 3.0;
        owner.append(1, 400.0, 200.0).expect("triangle expansion");
        assert_eq!(owner.vertices.len(), 24);
        assert_eq!(owner.vertices.capacity(), capacity);
    }

    #[wasm_bindgen_test]
    fn invalid_batches_leave_the_previous_frame_intact() {
        let mut owner = WebGpuVertexBuffer::new().expect("vertex owner allocation");
        owner.commands[0] = 3.0;
        owner.append(1, 100.0, 50.0).expect("initial triangle");
        let length = owner.byte_length();
        owner.commands[21] = 2.0;
        assert!(
            owner.append(2, 100.0, 50.0).is_err(),
            "malformed batch must fail atomically"
        );
        assert_eq!(
            owner.byte_length(),
            length,
            "valid prefix must not be published"
        );
        assert!(
            owner.append(257, 100.0, 50.0).is_err(),
            "staging bound must be enforced"
        );
        assert!(
            owner.append(1, f64::NAN, 50.0).is_err(),
            "invalid viewport must be rejected"
        );
        assert!(
            super::checked_vertex_len(MAX_VERTEX_BYTES / 4, 1).is_err(),
            "vertex budget must be checked before allocating"
        );
        assert!(
            super::checked_vertex_len(usize::MAX, 1).is_err(),
            "length arithmetic must not overflow"
        );
    }

    #[wasm_bindgen_test]
    fn staging_can_be_rebound_after_memory_growth() {
        let mut owner = WebGpuVertexBuffer::new().expect("vertex owner allocation");
        let pointer = owner.staging_ptr();
        let length = owner.staging_len();
        let memory: WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
        let before = Float64Array::new_with_byte_offset_and_length(
            &memory.buffer(),
            pointer as u32,
            length as u32,
        );
        before.set_index(0, 3.0);
        memory.grow(1);
        assert_eq!(
            before.length(),
            0,
            "growth must detach the old ordinary memory view"
        );
        let after = Float64Array::new_with_byte_offset_and_length(
            &memory.buffer(),
            pointer as u32,
            length as u32,
        );
        after.set_index(1, 25.0);
        after.set_index(2, 25.0);
        drop(after);
        drop(before);
        owner
            .append(1, 100.0, 50.0)
            .expect("rebound staging expansion");
        assert_eq!(
            owner.vertices[0..2],
            [-0.5, 0.0],
            "rebuilt view must write the live staging owner"
        );
        assert!(
            owner.retained_bytes() >= owner.byte_length(),
            "capacity accounting must cover uploaded data"
        );
    }
}
