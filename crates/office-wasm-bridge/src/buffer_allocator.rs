//! Stable Rust 1.100 allocation for retained, thread-owned bulk buffers.
//!
//! The pool caches only exact layouts. Live allocations are never reclaimed by
//! trimming or by changing limits. This measures managed allocations, not the
//! complete JS heap, other Rust allocations, or the WASM linear-memory peak.

use crate::BridgeError;
use serde::{Deserialize, Serialize};
use std::alloc::{AllocError, Allocator, Global, Layout};
use std::cell::Cell;
use std::marker::PhantomData;
use std::ptr::NonNull;

const CACHE_SLOTS: usize = 16;

/// Limits include allocated capacity rather than the current payload length.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct BufferPoolLimits {
    pub max_resident_bytes: usize,
    pub max_cached_bytes: usize,
    pub max_cached_block_bytes: usize,
}

impl BufferPoolLimits {
    /// A zero cache limit disables reuse without disabling live buffers.
    pub fn new(resident: usize, cached: usize, block: usize) -> Result<Self, BridgeError> {
        if resident == 0 || cached > resident || block > resident {
            return Err(BridgeError::new(
                "WASM_MEMORY_LIMIT",
                "Invalid retained-buffer pool limits",
            ));
        }
        Ok(Self {
            max_resident_bytes: resident,
            max_cached_bytes: cached,
            max_cached_block_bytes: block,
        })
    }
}

impl Default for BufferPoolLimits {
    fn default() -> Self {
        DEFAULT_LIMITS
    }
}

const DEFAULT_LIMITS: BufferPoolLimits = BufferPoolLimits {
    max_resident_bytes: 768 * 1024 * 1024,
    max_cached_bytes: 32 * 1024 * 1024,
    max_cached_block_bytes: 16 * 1024 * 1024,
};

/// Counters cover only buffers retained through this allocator in this thread.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
pub struct BufferPoolStats {
    pub live_bytes: usize,
    pub cached_bytes: usize,
    pub live_allocations: usize,
    pub cached_allocations: usize,
    pub peak_live_bytes: usize,
    pub peak_resident_bytes: usize,
    pub allocation_requests: u64,
    pub global_allocations: u64,
    pub cache_hits: u64,
    pub deallocation_requests: u64,
    pub global_deallocations: u64,
    pub allocation_failures: u64,
    pub reallocation_requests: u64,
    /// Conservative bound; the backing allocator may reallocate in place.
    pub reallocation_peak_upper_bound_bytes: usize,
    /// Zero-copy ownership handoffs to an ordinary Global-backed Vec.
    pub ownership_transfers: u64,
}

#[derive(Clone, Copy)]
struct FreeBlock {
    pointer: NonNull<u8>,
    layout: Layout,
}

#[derive(Clone, Copy)]
struct PoolState {
    limits: BufferPoolLimits,
    stats: BufferPoolStats,
    free: [Option<FreeBlock>; CACHE_SLOTS],
}

impl PoolState {
    const fn new() -> Self {
        Self {
            limits: DEFAULT_LIMITS,
            stats: BufferPoolStats {
                live_bytes: 0,
                cached_bytes: 0,
                live_allocations: 0,
                cached_allocations: 0,
                peak_live_bytes: 0,
                peak_resident_bytes: 0,
                allocation_requests: 0,
                global_allocations: 0,
                cache_hits: 0,
                deallocation_requests: 0,
                global_deallocations: 0,
                allocation_failures: 0,
                reallocation_requests: 0,
                reallocation_peak_upper_bound_bytes: 0,
                ownership_transfers: 0,
            },
            free: [None; CACHE_SLOTS],
        }
    }

    fn record_peak(&mut self) {
        self.stats.peak_live_bytes = self.stats.peak_live_bytes.max(self.stats.live_bytes);
        let resident = self
            .stats
            .live_bytes
            .saturating_add(self.stats.cached_bytes);
        self.stats.peak_resident_bytes = self.stats.peak_resident_bytes.max(resident);
    }

    fn evict(&mut self, index: usize) {
        if let Some(block) = self.free[index].take() {
            // SAFETY: this slot owns a Global allocation whose exact layout is
            // recorded. It has no live buffer, slice, or JS lease.
            unsafe { Global.deallocate(block.pointer, block.layout) };
            self.stats.cached_bytes -= block.layout.size();
            self.stats.cached_allocations -= 1;
            self.stats.global_deallocations = self.stats.global_deallocations.saturating_add(1);
        }
    }

    fn make_room(&mut self, live_bytes: usize) -> bool {
        if live_bytes > self.limits.max_resident_bytes {
            return false;
        }
        for index in 0..CACHE_SLOTS {
            if live_bytes.saturating_add(self.stats.cached_bytes) <= self.limits.max_resident_bytes
            {
                break;
            }
            self.evict(index);
        }
        true
    }
}

struct BufferPool {
    state: Cell<PoolState>,
}

impl Drop for BufferPool {
    fn drop(&mut self) {
        let mut state = self.state.get();
        for index in 0..CACHE_SLOTS {
            state.evict(index);
        }
        // Live buffers own their allocations independently. A later TLS
        // destructor can still free them directly through Global.
    }
}

thread_local! {
    static BUFFER_POOL: BufferPool = const { BufferPool { state: Cell::new(PoolState::new()) } };
}

/// Exact-layout allocator shared by the bulk owners on one Worker thread.
///
/// The marker prevents transferring allocation ownership to another native
/// thread. Moving the allocator or its buffer in the current thread preserves
/// every live allocation. Methods use fixed storage and never unwind.
#[derive(Debug)]
pub struct WorkerBufferAllocator {
    maximum_bytes: usize,
    thread_owner: PhantomData<*mut ()>,
}

impl WorkerBufferAllocator {
    /// Each allocation is additionally bounded by this input/task byte limit.
    pub fn new(maximum_bytes: usize) -> Self {
        Self {
            maximum_bytes,
            thread_owner: PhantomData,
        }
    }

    fn reallocate(
        &self,
        pointer: NonNull<u8>,
        old: Layout,
        new: Layout,
        operation: Reallocation,
    ) -> Result<NonNull<[u8]>, AllocError> {
        if old.size() == 0 {
            return if matches!(operation, Reallocation::GrowZeroed) {
                self.allocate_zeroed(new)
            } else {
                self.allocate(new)
            };
        }
        if new.size() == 0 {
            let result = Global.allocate(new)?;
            // SAFETY: the caller passed the live allocation and its exact
            // fitting layout; a zero-size replacement cannot fail after this.
            unsafe { self.deallocate(pointer, old) };
            return Ok(result);
        }
        if old == new {
            return Ok(NonNull::slice_from_raw_parts(pointer, new.size()));
        }
        BUFFER_POOL
            .try_with(|pool| {
                let mut state = pool.state.get();
                state.stats.reallocation_requests =
                    state.stats.reallocation_requests.saturating_add(1);
                let live = state
                    .stats
                    .live_bytes
                    .saturating_sub(old.size())
                    .checked_add(new.size());
                // A realloc may allocate a replacement before freeing old.
                // Reserve that conservative peak, including other live owners.
                let replacement_peak = state.stats.live_bytes.checked_add(new.size());
                if new.size() > self.maximum_bytes
                    || live.is_none()
                    || !replacement_peak.is_some_and(|bytes| state.make_room(bytes))
                {
                    state.stats.allocation_failures =
                        state.stats.allocation_failures.saturating_add(1);
                    pool.state.set(state);
                    return Err(AllocError);
                }
                let upper_bound = state
                    .stats
                    .live_bytes
                    .saturating_add(new.size())
                    .saturating_add(state.stats.cached_bytes);
                // SAFETY: the public Allocator caller supplies the live block,
                // fitting old layout and the size ordering for this operation.
                // Every managed allocation is backed by Global with that layout.
                let result = unsafe {
                    match operation {
                        Reallocation::Grow => Global.grow(pointer, old, new),
                        Reallocation::GrowZeroed => Global.grow_zeroed(pointer, old, new),
                        Reallocation::Shrink => Global.shrink(pointer, old, new),
                    }
                };
                match result {
                    Ok(block) => {
                        state.stats.live_bytes = live.unwrap_or(state.stats.live_bytes);
                        state.stats.reallocation_peak_upper_bound_bytes = state
                            .stats
                            .reallocation_peak_upper_bound_bytes
                            .max(upper_bound);
                        state.record_peak();
                        pool.state.set(state);
                        Ok(NonNull::slice_from_raw_parts(block.cast(), new.size()))
                    }
                    Err(error) => {
                        state.stats.allocation_failures =
                            state.stats.allocation_failures.saturating_add(1);
                        pool.state.set(state);
                        Err(error)
                    }
                }
            })
            .unwrap_or(Err(AllocError))
    }

    /// Removes accounting without freeing the allocation, when Global takes
    /// sole ownership. The caller must construct a Vec with the same layout.
    pub(crate) fn transfer_to_global(&self, layout: Layout) {
        if layout.size() == 0 {
            return;
        }
        let _ = BUFFER_POOL.try_with(|pool| {
            let mut state = pool.state.get();
            state.stats.live_bytes -= layout.size();
            state.stats.live_allocations -= 1;
            state.stats.ownership_transfers = state.stats.ownership_transfers.saturating_add(1);
            pool.state.set(state);
        });
    }
}

enum Reallocation {
    Grow,
    GrowZeroed,
    Shrink,
}

// SAFETY: live blocks are disjoint Global allocations with exactly the
// requested layout. Cached blocks have no live owner and are reused only for
// an identical layout. Limits and trimming never invalidate a live block.
// Reallocation failure preserves the old block, zeroing delegates to Global,
// and all methods use non-panicking fixed storage and TLS try_with.
unsafe impl Allocator for WorkerBufferAllocator {
    fn allocate(&self, layout: Layout) -> Result<NonNull<[u8]>, AllocError> {
        if layout.size() == 0 {
            return Global.allocate(layout);
        }
        BUFFER_POOL
            .try_with(|pool| {
                let mut state = pool.state.get();
                state.stats.allocation_requests = state.stats.allocation_requests.saturating_add(1);
                if layout.size() > self.maximum_bytes {
                    state.stats.allocation_failures =
                        state.stats.allocation_failures.saturating_add(1);
                    pool.state.set(state);
                    return Err(AllocError);
                }
                let live = state.stats.live_bytes.checked_add(layout.size());
                if let Some(index) = state
                    .free
                    .iter()
                    .position(|entry| entry.is_some_and(|block| block.layout == layout))
                {
                    if let Some(block) = state.free[index].take() {
                        state.stats.cached_bytes -= layout.size();
                        state.stats.cached_allocations -= 1;
                        state.stats.live_bytes = live.unwrap_or(state.stats.live_bytes);
                        state.stats.live_allocations += 1;
                        state.stats.cache_hits = state.stats.cache_hits.saturating_add(1);
                        state.record_peak();
                        pool.state.set(state);
                        return Ok(NonNull::slice_from_raw_parts(block.pointer, layout.size()));
                    }
                }
                if !live.is_some_and(|bytes| state.make_room(bytes)) {
                    state.stats.allocation_failures =
                        state.stats.allocation_failures.saturating_add(1);
                    pool.state.set(state);
                    return Err(AllocError);
                }
                match Global.allocate(layout) {
                    Ok(block) => {
                        state.stats.live_bytes = live.unwrap_or(state.stats.live_bytes);
                        state.stats.live_allocations += 1;
                        state.stats.global_allocations =
                            state.stats.global_allocations.saturating_add(1);
                        state.record_peak();
                        pool.state.set(state);
                        Ok(NonNull::slice_from_raw_parts(block.cast(), layout.size()))
                    }
                    Err(error) => {
                        state.stats.allocation_failures =
                            state.stats.allocation_failures.saturating_add(1);
                        pool.state.set(state);
                        Err(error)
                    }
                }
            })
            .unwrap_or(Err(AllocError))
    }

    unsafe fn deallocate(&self, pointer: NonNull<u8>, layout: Layout) {
        if layout.size() == 0 {
            return;
        }
        let result = BUFFER_POOL.try_with(|pool| {
            let mut state = pool.state.get();
            state.stats.live_bytes -= layout.size();
            state.stats.live_allocations -= 1;
            state.stats.deallocation_requests = state.stats.deallocation_requests.saturating_add(1);
            let cached = state.stats.cached_bytes.checked_add(layout.size());
            let slot = state.free.iter().position(Option::is_none);
            if layout.size() <= state.limits.max_cached_block_bytes
                && cached.is_some_and(|bytes| bytes <= state.limits.max_cached_bytes)
                && let Some(index) = slot
            {
                state.free[index] = Some(FreeBlock { pointer, layout });
                state.stats.cached_bytes = cached.unwrap_or(state.stats.cached_bytes);
                state.stats.cached_allocations += 1;
            } else {
                // SAFETY: the caller passed the live managed block's exact
                // fitting layout; sole ownership is being relinquished.
                unsafe { Global.deallocate(pointer, layout) };
                state.stats.global_deallocations =
                    state.stats.global_deallocations.saturating_add(1);
            }
            pool.state.set(state);
        });
        if result.is_err() {
            // SAFETY: TLS destruction cannot invalidate a live allocation;
            // its unique owner still supplies the Global-backed block.
            unsafe { Global.deallocate(pointer, layout) };
        }
    }

    unsafe fn grow(
        &self,
        pointer: NonNull<u8>,
        old: Layout,
        new: Layout,
    ) -> Result<NonNull<[u8]>, AllocError> {
        self.reallocate(pointer, old, new, Reallocation::Grow)
    }

    unsafe fn grow_zeroed(
        &self,
        pointer: NonNull<u8>,
        old: Layout,
        new: Layout,
    ) -> Result<NonNull<[u8]>, AllocError> {
        self.reallocate(pointer, old, new, Reallocation::GrowZeroed)
    }

    unsafe fn shrink(
        &self,
        pointer: NonNull<u8>,
        old: Layout,
        new: Layout,
    ) -> Result<NonNull<[u8]>, AllocError> {
        self.reallocate(pointer, old, new, Reallocation::Shrink)
    }
}

/// Reads counters without allocating or inspecting any payload.
pub fn buffer_pool_stats() -> BufferPoolStats {
    BUFFER_POOL
        .try_with(|pool| pool.state.get().stats)
        .unwrap_or_default()
}

/// Changes capacity limits, releasing unused cache entries as needed.
/// Live owners are retained; a resident limit below live capacity is rejected.
pub fn set_buffer_pool_limits(limits: BufferPoolLimits) -> Result<(), BridgeError> {
    BufferPoolLimits::new(
        limits.max_resident_bytes,
        limits.max_cached_bytes,
        limits.max_cached_block_bytes,
    )?;
    BUFFER_POOL
        .try_with(|pool| {
            let mut state = pool.state.get();
            if state.stats.live_bytes > limits.max_resident_bytes {
                return Err(BridgeError::new(
                    "WASM_MEMORY_LIMIT",
                    "Live retained buffers exceed new pool limits",
                ));
            }
            state.limits = limits;
            for index in 0..CACHE_SLOTS {
                let too_large = state.free[index]
                    .is_some_and(|block| block.layout.size() > limits.max_cached_block_bytes);
                if too_large || state.stats.cached_bytes > limits.max_cached_bytes {
                    state.evict(index);
                }
            }
            state.make_room(state.stats.live_bytes);
            pool.state.set(state);
            Ok(())
        })
        .unwrap_or_else(|_| {
            Err(BridgeError::new(
                "WASM_MEMORY_LIMIT",
                "Buffer pool is unavailable",
            ))
        })
}

/// Frees every unused block. WASM memory pages themselves cannot shrink;
/// released blocks become available to the backing allocator.
pub fn trim_buffer_pool() -> BufferPoolStats {
    BUFFER_POOL
        .try_with(|pool| {
            let mut state = pool.state.get();
            for index in 0..CACHE_SLOTS {
                state.evict(index);
            }
            pool.state.set(state);
            state.stats
        })
        .unwrap_or_default()
}
