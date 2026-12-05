use crate::retained_buffer::UninitializedBuffer;
use crate::typed_array_access;
use crate::{BoundaryCopyStats, BridgeError, error_to_js, to_control};
use crate::{
    BufferPoolLimits, RetainedBuffer, buffer_pool_stats, from_control, set_buffer_pool_limits,
    trim_buffer_pool,
};
use js_sys::{
    ArrayBuffer, Float64Array, Object, Uint8Array, Uint16Array, Uint32Array, WebAssembly,
};
use serde::Serialize;
use std::cell::{Cell, RefCell};
use wasm_bindgen::{JsCast, prelude::*};

#[wasm_bindgen]
extern "C" {
    #[wasm_bindgen(js_name = Uint8Array)]
    type ReadableBufferProbe;

    #[wasm_bindgen(constructor, catch, js_class = "Uint8Array")]
    fn probe_buffer(
        buffer: &JsValue,
        byte_offset: u32,
        length: u32,
    ) -> Result<ReadableBufferProbe, JsValue>;
}

thread_local! {
    static NEXT_OWNER: Cell<u32> = const { Cell::new(1) };
    static NEXT_LEASE: Cell<u32> = const { Cell::new(1) };
}

fn owner_id() -> u32 {
    NEXT_OWNER.with(|next| {
        let value = next.get();
        next.set(value.wrapping_add(1).max(1));
        value
    })
}

fn lease_token() -> Result<u32, JsValue> {
    NEXT_LEASE.with(|next| {
        let token = next.get();
        let successor = token.checked_add(1).ok_or_else(|| {
            error_to_js(BridgeError::new(
                "WASM_LEASE_LIMIT",
                "Buffer lease token space is exhausted",
            ))
        })?;
        next.set(successor);
        Ok(token)
    })
}

fn current_memory_buffer() -> JsValue {
    let memory: WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
    memory.buffer()
}

pub fn is_linear_memory_buffer(buffer: &JsValue) -> bool {
    Object::is(buffer, &current_memory_buffer())
}

pub fn reject_linear_memory_input(buffer: &JsValue) -> Result<(), JsValue> {
    // Allocating the destination can grow memory and detach the source view.
    // Internal kernels borrow Rust slices instead of re-entering this API.
    if is_linear_memory_buffer(buffer) {
        Err(error_to_js(BridgeError::new(
            "WASM_INPUT_ALIAS",
            "Input must be an independent buffer, not this WASM memory",
        )))
    } else {
        Ok(())
    }
}

fn validate_input_buffer(buffer: &JsValue) -> Result<(), JsValue> {
    reject_linear_memory_input(buffer)?;
    // Ordinary task ownership assumes an immutable input during this copy.
    // A SharedArrayBuffer can change from another agent while being copied;
    // it needs a separately versioned atomic/snapshot protocol, not this path.
    if !buffer.is_instance_of::<ArrayBuffer>() {
        return Err(error_to_js(BridgeError::new(
            "WASM_INPUT_SHARED",
            "Input must use an ordinary independent ArrayBuffer",
        )));
    }
    // Detached TypedArrays report length 0, just like a legitimate empty
    // input. A caught, zero-length view constructor distinguishes them without
    // copying any payload or requiring the newer ArrayBuffer.detached getter.
    ReadableBufferProbe::probe_buffer(buffer, 0, 0)
        .map(|_| ())
        .map_err(|_| {
            error_to_js(BridgeError::new(
                "WASM_BUFFER_DETACHED",
                "Input buffer was detached or is not readable",
            ))
        })
}

pub fn copy_bytes_in(
    input: &Uint8Array,
    maximum: u32,
    stats: &mut BoundaryCopyStats,
) -> Result<RetainedBuffer<u8>, JsValue> {
    validate_input_buffer(&input.buffer())?;
    typed_array_access::validate_view(input.as_ref())?;
    let length = input.length() as usize;
    if length > maximum as usize {
        return Err(error_to_js(BridgeError::new(
            "WASM_MEMORY_LIMIT",
            "Input buffer exceeds its budget",
        )));
    }
    let mut output = UninitializedBuffer::new(length, maximum as usize).map_err(error_to_js)?;
    input.copy_to_uninit(output.as_mut_slice());
    // SAFETY: the synchronous copy initialized every element of the exact-length
    // destination; the independent input cannot be detached by WASM memory.grow.
    let output = unsafe { output.assume_init() };
    stats.input(length);
    Ok(output)
}

pub fn copy_numbers_in(
    input: &Float64Array,
    maximum: u32,
    stats: &mut BoundaryCopyStats,
) -> Result<RetainedBuffer<f64>, JsValue> {
    validate_input_buffer(&input.buffer())?;
    typed_array_access::validate_view(input.as_ref())?;
    let length = input.length() as usize;
    let bytes = length.checked_mul(8).ok_or_else(|| {
        error_to_js(BridgeError::new(
            "WASM_MEMORY_LIMIT",
            "Numeric buffer size overflow",
        ))
    })?;
    if bytes > maximum as usize {
        return Err(error_to_js(BridgeError::new(
            "WASM_MEMORY_LIMIT",
            "Numeric input exceeds its budget",
        )));
    }
    let mut output = UninitializedBuffer::new(length, maximum as usize).map_err(error_to_js)?;
    input.copy_to_uninit(output.as_mut_slice());
    // SAFETY: copy_to_uninit initialized the entire owned f64 destination before
    // any Rust slice is exposed. There is no await or reentry during this copy.
    let output = unsafe { output.assume_init() };
    stats.input(bytes);
    Ok(output)
}

/// Copy independent UTF-16 code units into the same bounded allocator used by
/// other bulk inputs. Code units (including isolated surrogates) are preserved.
/// Shared, detached, WASM-aliased and resized out-of-bounds views are rejected
/// before allocation. A valid subview copies only its own interval.
pub fn copy_text_units_in(
    input: &Uint16Array,
    maximum: u32,
    stats: &mut BoundaryCopyStats,
) -> Result<RetainedBuffer<u16>, JsValue> {
    validate_input_buffer(&input.buffer())?;
    typed_array_access::validate_view(input.as_ref())?;
    let length = input.length() as usize;
    let bytes = length.checked_mul(2).ok_or_else(|| {
        error_to_js(BridgeError::new(
            "WASM_MEMORY_LIMIT",
            "UTF-16 byte size overflow",
        ))
    })?;
    if bytes > maximum as usize {
        return Err(error_to_js(BridgeError::new(
            "WASM_MEMORY_LIMIT",
            "UTF-16 input exceeds its budget",
        )));
    }
    let mut output = UninitializedBuffer::new(length, maximum as usize).map_err(error_to_js)?;
    input.copy_to_uninit(output.as_mut_slice());
    // SAFETY: this synchronous copy initialized the complete exact-length u16
    // allocation. The input is independent, cannot change from another agent,
    // and no await/reentry occurs before the initialized owner is returned.
    let output = unsafe { output.assume_init() };
    stats.input(bytes);
    Ok(output)
}

pub fn copy_indices_in(
    input: &Uint32Array,
    maximum: u32,
    stats: &mut BoundaryCopyStats,
) -> Result<RetainedBuffer<u32>, JsValue> {
    validate_input_buffer(&input.buffer())?;
    typed_array_access::validate_view(input.as_ref())?;
    let length = input.length() as usize;
    let bytes = length.checked_mul(4).ok_or_else(|| {
        error_to_js(BridgeError::new(
            "WASM_MEMORY_LIMIT",
            "Index buffer size overflow",
        ))
    })?;
    if bytes > maximum as usize {
        return Err(error_to_js(BridgeError::new(
            "WASM_MEMORY_LIMIT",
            "Index input exceeds its budget",
        )));
    }
    let mut output = UninitializedBuffer::new(length, maximum as usize).map_err(error_to_js)?;
    input.copy_to_uninit(output.as_mut_slice());
    // SAFETY: the exact-length index destination is completely initialized by
    // the preceding synchronous copy, with the allocation owner still live.
    let output = unsafe { output.assume_init() };
    stats.input(bytes);
    Ok(output)
}

/// The independent JS destination is allocated before the temporary WASM
/// view. The view never escapes this function and no allocating WASM call,
/// arbitrary callback or await occurs while it exists.
pub fn copy_bytes_out(bytes: &[u8], stats: &mut BoundaryCopyStats) -> Result<Uint8Array, JsValue> {
    let length = u32::try_from(bytes.len()).map_err(|_| {
        error_to_js(BridgeError::new(
            "WASM_MEMORY_LIMIT",
            "Output does not fit a TypedArray",
        ))
    })?;
    let output = typed_array_access::bytes(length)?;
    // SAFETY: bytes remain borrowed and stable until set completes. All Rust
    // allocation and the destination allocation happened before acquiring view.
    let view = unsafe { Uint8Array::view(bytes) };
    output.set(&view, 0);
    drop(view);
    stats.output(bytes.len());
    Ok(output)
}

pub fn copy_indices_out(
    indices: &[u32],
    stats: &mut BoundaryCopyStats,
) -> Result<Uint32Array, JsValue> {
    let length = u32::try_from(indices.len()).map_err(|_| {
        error_to_js(BridgeError::new(
            "WASM_MEMORY_LIMIT",
            "Index output does not fit a TypedArray",
        ))
    })?;
    let bytes = indices.len().checked_mul(4).ok_or_else(|| {
        error_to_js(BridgeError::new(
            "WASM_MEMORY_LIMIT",
            "Index output size overflow",
        ))
    })?;
    let output = typed_array_access::indices(length)?;
    // SAFETY: same synchronous, immutable lease as copy_bytes_out.
    let view = unsafe { Uint32Array::view(indices) };
    output.set(&view, 0);
    drop(view);
    stats.output(bytes);
    Ok(output)
}

pub fn copy_numbers_out(
    values: &[f64],
    stats: &mut BoundaryCopyStats,
) -> Result<Float64Array, JsValue> {
    let length = u32::try_from(values.len()).map_err(|_| {
        error_to_js(BridgeError::new(
            "WASM_MEMORY_LIMIT",
            "Numeric output does not fit a TypedArray",
        ))
    })?;
    let bytes = values.len().checked_mul(8).ok_or_else(|| {
        error_to_js(BridgeError::new(
            "WASM_MEMORY_LIMIT",
            "Numeric output size overflow",
        ))
    })?;
    let output = typed_array_access::numbers(length)?;
    // SAFETY: values belong to the live result owner. Destination allocation is
    // complete; this view is used only by synchronous set and never escapes.
    let view = unsafe { Float64Array::view(values) };
    output.set(&view, 0);
    drop(view);
    stats.output(bytes);
    Ok(output)
}

struct ActiveByteLease {
    token: u32,
    epoch: u32,
}

#[wasm_bindgen]
pub struct ByteLeaseBuffer {
    bytes: Option<RetainedBuffer<u8>>,
    owner: u32,
    generation: u32,
    lease: Option<ActiveByteLease>,
    memory_epoch: Cell<u32>,
    memory_pages: Cell<usize>,
    memory_buffer: RefCell<JsValue>,
    stats: BoundaryCopyStats,
}

impl ByteLeaseBuffer {
    pub fn from_vec(bytes: Vec<u8>, stats: BoundaryCopyStats) -> Self {
        Self::from_retained(bytes.into(), stats)
    }

    fn from_retained(bytes: RetainedBuffer<u8>, stats: BoundaryCopyStats) -> Self {
        Self {
            bytes: Some(bytes),
            owner: owner_id(),
            generation: 1,
            lease: None,
            memory_epoch: Cell::new(0),
            memory_pages: Cell::new(core::arch::wasm32::memory_size::<0>()),
            memory_buffer: RefCell::new(current_memory_buffer()),
            stats,
        }
    }

    fn observe_memory_epoch(&self) -> u32 {
        let current = current_memory_buffer();
        let pages = core::arch::wasm32::memory_size::<0>();
        if pages != self.memory_pages.get() || !Object::is(&current, &self.memory_buffer.borrow()) {
            *self.memory_buffer.borrow_mut() = current;
            self.memory_pages.set(pages);
            self.memory_epoch
                .set(self.memory_epoch.get().wrapping_add(1));
        }
        self.memory_epoch.get()
    }

    pub fn as_slice(&self) -> Result<&[u8], JsValue> {
        self.bytes.as_deref().ok_or_else(|| {
            error_to_js(BridgeError::new(
                "WASM_BUFFER_DISPOSED",
                "Buffer owner was disposed",
            ))
        })
    }

    fn active_lease(&self, token: u32) -> Result<&ActiveByteLease, JsValue> {
        self.lease
            .as_ref()
            .filter(|lease| lease.token == token)
            .ok_or_else(|| {
                error_to_js(BridgeError::new(
                    "WASM_LEASE_STALE",
                    "Invalid or foreign buffer lease token",
                ))
            })
    }

    /// Moves unleased storage into Vec. Rejection preserves this owner and any
    /// existing lease, so a failed attempt cannot return live storage to the pool.
    pub fn take_vec(&mut self) -> Result<Vec<u8>, JsValue> {
        if self.lease.is_some() {
            return Err(error_to_js(BridgeError::new(
                "WASM_LEASE_ACTIVE",
                "Cannot consume an active buffer lease",
            )));
        }
        let bytes = self.bytes.take().ok_or_else(|| {
            error_to_js(BridgeError::new(
                "WASM_BUFFER_DISPOSED",
                "Buffer owner was disposed",
            ))
        })?;
        self.generation = self.generation.wrapping_add(1).max(1);
        Ok(bytes.into_vec())
    }
}

#[wasm_bindgen]
impl ByteLeaseBuffer {
    #[wasm_bindgen(constructor)]
    pub fn new(input: Uint8Array, maximum_bytes: u32) -> Result<ByteLeaseBuffer, JsValue> {
        let mut stats = BoundaryCopyStats::default();
        let bytes = copy_bytes_in(&input, maximum_bytes, &mut stats)?;
        Ok(Self::from_retained(bytes, stats))
    }

    #[wasm_bindgen(getter)]
    pub fn byte_length(&self) -> Result<u32, JsValue> {
        Ok(self.as_slice()?.len() as u32)
    }

    /// Returns an opaque token usable only with this owner and lease lifetime.
    /// It is not the numeric generation published by `metadata`.
    pub fn begin_lease(&mut self) -> Result<u32, JsValue> {
        self.as_slice()?;
        if self.lease.is_some() {
            return Err(error_to_js(BridgeError::new(
                "WASM_LEASE_ACTIVE",
                "Buffer already has an active lease",
            )));
        }
        let token = lease_token()?;
        self.lease = Some(ActiveByteLease {
            token,
            epoch: self.observe_memory_epoch(),
        });
        Ok(token)
    }

    /// Low-level synchronous lease. Keep this owner alive, never free/consume it
    /// or re-enter allocating WASM while reading. After ANY memory.grow obtain
    /// a fresh view. Public callers should prefer copy_bytes instead.
    pub fn lease_view(&self, token: u32) -> Result<Uint8Array, JsValue> {
        let lease = self.active_lease(token)?;
        if self.observe_memory_epoch() != lease.epoch {
            return Err(error_to_js(BridgeError::new(
                "WASM_MEMORY_CHANGED",
                "Memory changed during the lease; end it and acquire a new lease",
            )));
        }
        // SAFETY: storage is immutable while leased. The caller is responsible
        // for synchronous lifetime and memory-epoch rules, as documented above.
        Ok(unsafe { Uint8Array::view(self.as_slice()?) })
    }

    pub fn end_lease(&mut self, token: u32) -> Result<(), JsValue> {
        self.active_lease(token)?;
        self.lease = None;
        self.generation = self.generation.wrapping_add(1).max(1);
        Ok(())
    }

    pub fn copy_bytes(&mut self) -> Result<Uint8Array, JsValue> {
        if self.lease.is_some() {
            return Err(error_to_js(BridgeError::new(
                "WASM_LEASE_ACTIVE",
                "Release the low-level lease before copying",
            )));
        }
        let bytes = self.bytes.as_deref().ok_or_else(|| {
            error_to_js(BridgeError::new(
                "WASM_BUFFER_DISPOSED",
                "Buffer owner was disposed",
            ))
        })?;
        copy_bytes_out(bytes, &mut self.stats)
    }

    pub fn metadata(&self) -> Result<JsValue, JsValue> {
        if self.lease.is_some() {
            return Err(error_to_js(BridgeError::new(
                "WASM_LEASE_ACTIVE",
                "Read allocating metadata before beginning a lease",
            )));
        }
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'a> {
            owner_id: u32,
            generation: u32,
            byte_length: usize,
            element_type: &'static str,
            byte_offset: usize,
            length: usize,
            memory_epoch: u32,
            access: &'static str,
            transfer: &'a BoundaryCopyStats,
            allocator: &'static str,
            capacity_bytes: usize,
        }
        let bytes = self.as_slice()?;
        to_control(&Metadata {
            owner_id: self.owner,
            generation: self.generation,
            byte_length: bytes.len(),
            element_type: "u8",
            byte_offset: bytes.as_ptr() as usize,
            length: bytes.len(),
            memory_epoch: self.observe_memory_epoch(),
            access: "read",
            transfer: &self.stats,
            allocator: if self.bytes.as_ref().is_some_and(RetainedBuffer::is_managed) {
                "rust-1.100-bounded-pool"
            } else {
                "global"
            },
            capacity_bytes: self.bytes.as_ref().map_or(0, RetainedBuffer::capacity),
        })
    }

    pub fn dispose(&mut self) -> Result<(), JsValue> {
        if self.lease.is_some() {
            return Err(error_to_js(BridgeError::new(
                "WASM_LEASE_ACTIVE",
                "Cannot dispose an active buffer lease",
            )));
        }
        self.as_slice()?;
        self.bytes = None;
        self.generation = self.generation.wrapping_add(1).max(1);
        Ok(())
    }
}

/// Managed capacity and reuse counters for this WASM instance and thread.
#[wasm_bindgen]
pub fn wasm_buffer_pool_metadata() -> Result<JsValue, JsValue> {
    to_control(&buffer_pool_stats())
}

/// Releases unused cached blocks; live buffers and leases remain owned.
#[wasm_bindgen]
pub fn wasm_trim_buffer_pool() -> Result<JsValue, JsValue> {
    to_control(&trim_buffer_pool())
}

/// Applies explicit capacity limits without changing ownership of live buffers.
#[wasm_bindgen]
pub fn wasm_configure_buffer_pool(limits: JsValue) -> Result<JsValue, JsValue> {
    let limits: BufferPoolLimits = from_control(limits)?;
    set_buffer_pool_limits(limits).map_err(error_to_js)?;
    wasm_buffer_pool_metadata()
}
