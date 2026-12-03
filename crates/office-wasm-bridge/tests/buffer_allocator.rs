use office_wasm_bridge::{
    BufferPoolLimits, RetainedBuffer, WorkerBufferAllocator, buffer_pool_stats,
    set_buffer_pool_limits, trim_buffer_pool,
};
use std::alloc::{Allocator, Layout};
use std::ptr::NonNull;
use std::slice;

fn reset_pool(resident: usize, cached: usize, block: usize) {
    let before = trim_buffer_pool();
    assert_eq!(
        before.live_bytes, 0,
        "each test starts after all owners have been released"
    );
    set_buffer_pool_limits(
        BufferPoolLimits::new(resident, cached, block).expect("test limits are valid"),
    )
    .expect("no live owner prevents reconfiguration");
}

#[test]
fn exact_layout_reuse_zeros_previous_content_without_sharing_live_storage() {
    reset_pool(1024, 512, 512);
    let before = buffer_pool_stats();
    let mut first = RetainedBuffer::<u32>::try_zeroed(32, 128).expect("fits exact budget");
    first.fill(0x1234_abcd);
    let pointer = first.as_ptr();
    let second = RetainedBuffer::<u32>::try_zeroed(32, 128).expect("independent live owner");
    assert_ne!(
        second.as_ptr(),
        pointer,
        "a live allocation cannot be reused"
    );
    drop(first);
    let reused = RetainedBuffer::<u32>::try_zeroed(32, 128).expect("released block is reusable");
    assert_eq!(
        reused.as_ptr(),
        pointer,
        "the identical released layout is reused"
    );
    assert!(
        reused.iter().all(|value| *value == 0),
        "old payload never leaks to a new owner"
    );
    let during = buffer_pool_stats();
    assert_eq!(during.live_bytes, 256);
    assert_eq!(during.global_allocations - before.global_allocations, 2);
    assert_eq!(during.cache_hits - before.cache_hits, 1);
    drop(second);
    drop(reused);
    let after = trim_buffer_pool();
    assert_eq!((after.live_bytes, after.cached_bytes), (0, 0));
}

#[test]
fn pool_budget_evicts_only_unused_blocks_and_preserves_live_owner_on_failure() {
    reset_pool(128, 128, 128);
    let mut live = RetainedBuffer::<u8>::try_zeroed(80, 80).expect("live block fits");
    live[0] = 77;
    let cached = RetainedBuffer::<u8>::try_zeroed(48, 48).expect("fills resident capacity");
    drop(cached);
    let failures = buffer_pool_stats().allocation_failures;
    let error = RetainedBuffer::<u8>::try_zeroed(49, 49).expect_err("live capacity exceeds bound");
    assert_eq!(error.code, "WASM_MEMORY_LIMIT");
    assert_eq!(buffer_pool_stats().allocation_failures, failures + 1);
    assert_eq!(
        live[0], 77,
        "allocation failure cannot invalidate another owner"
    );
    let different_layout = RetainedBuffer::<u32>::try_zeroed(12, 48)
        .expect("unused u8 layout is evicted before allocating u32");
    assert_eq!(buffer_pool_stats().cached_bytes, 0);
    assert_eq!(buffer_pool_stats().live_bytes, 128);
    drop(different_layout);
    drop(live);
    trim_buffer_pool();
}

#[test]
fn limits_cannot_reclaim_live_payload_and_trimming_does_not_touch_it() {
    reset_pool(256, 128, 128);
    let mut live = RetainedBuffer::<f64>::try_zeroed(8, 64).expect("fits");
    live[3] = 17.5;
    let unused = RetainedBuffer::<u8>::try_zeroed(64, 64).expect("fits");
    drop(unused);
    let before = buffer_pool_stats();
    let error = set_buffer_pool_limits(BufferPoolLimits::new(63, 0, 0).expect("valid limits"))
        .expect_err("cannot reduce below live capacity");
    assert_eq!(error.code, "WASM_MEMORY_LIMIT");
    assert_eq!(
        buffer_pool_stats(),
        before,
        "rejected limits leave accounting unchanged"
    );
    let after = trim_buffer_pool();
    assert_eq!((after.live_bytes, after.cached_bytes), (64, 0));
    assert_eq!(live[3], 17.5, "trim only releases slots without owners");
    drop(live);
    trim_buffer_pool();
}

#[test]
fn zero_size_and_overflow_rejection_have_no_live_allocation() {
    reset_pool(128, 0, 0);
    let before = buffer_pool_stats();
    let empty = RetainedBuffer::<f64>::try_zeroed(0, 0).expect("empty input fits zero budget");
    assert!(
        empty.is_empty(),
        "zero-length storage is a valid aligned slice"
    );
    assert_eq!(empty.capacity(), 0);
    assert!(
        RetainedBuffer::<f64>::try_zeroed(usize::MAX, 128).is_err(),
        "layout overflow is rejected"
    );
    assert!(
        RetainedBuffer::<f64>::try_zeroed(2, 15).is_err(),
        "byte budget includes element size"
    );
    assert_eq!(buffer_pool_stats().live_bytes, before.live_bytes);
    drop(empty);
    assert_eq!(
        buffer_pool_stats().live_allocations,
        before.live_allocations
    );
}

#[test]
fn zero_copy_global_handoff_preserves_pointer_length_capacity_and_contents() {
    reset_pool(256, 128, 128);
    let before = buffer_pool_stats();
    let mut buffer = RetainedBuffer::<u32>::try_zeroed(8, 32).expect("fits");
    buffer.copy_from_slice(&[3, 5, 8, 13, 21, 34, 55, 89]);
    let pointer = buffer.as_ptr();
    let values = buffer.into_vec();
    assert_eq!(
        values.as_ptr(),
        pointer,
        "ownership handoff cannot add a payload copy"
    );
    assert_eq!((values.len(), values.capacity()), (8, 8));
    assert_eq!(values, vec![3, 5, 8, 13, 21, 34, 55, 89]);
    let during = buffer_pool_stats();
    assert_eq!((during.live_bytes, during.cached_bytes), (0, 0));
    assert_eq!(during.ownership_transfers - before.ownership_transfers, 1);
    drop(values);
    assert_eq!(
        buffer_pool_stats(),
        during,
        "Global now owns deallocation independently"
    );
}

#[test]
fn ordinary_vec_inputs_keep_their_existing_ownership_without_copy_or_pool_charge() {
    reset_pool(128, 64, 64);
    let before = buffer_pool_stats();
    let mut values = Vec::with_capacity(16);
    values.extend_from_slice(&[1u8, 2, 3]);
    let pointer = values.as_ptr();
    let buffer = RetainedBuffer::from(values);
    assert!(
        !buffer.is_managed(),
        "native input remains owned by its original allocator"
    );
    assert_eq!(buffer.as_ptr(), pointer);
    assert_eq!(buffer.capacity(), 16);
    let values = buffer.into_vec();
    assert_eq!(values.as_ptr(), pointer);
    drop(values);
    assert_eq!(buffer_pool_stats(), before);
}

#[test]
fn allocator_growth_zeroing_shrink_alignment_and_failed_growth_keep_contract() {
    reset_pool(4096, 0, 0);
    let allocator = WorkerBufferAllocator::new(256);
    let old = Layout::from_size_align(32, 64).expect("valid aligned layout");
    let block = allocator.allocate_zeroed(old).expect("fits");
    let pointer: NonNull<u8> = block.cast();
    assert_eq!(pointer.as_ptr() as usize % 64, 0);
    // SAFETY: this test uniquely owns the initialized 32-byte allocation.
    unsafe { pointer.as_ptr().write_bytes(0x45, 32) };
    let new = Layout::from_size_align(96, 128).expect("valid grown layout");
    // SAFETY: old is the exact fitting layout of this live unique block, and
    // new grows capacity. Successful reallocation invalidates the old pointer.
    let grown =
        unsafe { allocator.grow_zeroed(pointer, old, new) }.expect("bounded growth succeeds");
    let pointer: NonNull<u8> = grown.cast();
    assert_eq!(pointer.as_ptr() as usize % 128, 0);
    // SAFETY: grow_zeroed preserved the old prefix and initialized all new bytes.
    let bytes = unsafe { slice::from_raw_parts(pointer.as_ptr(), 96) };
    assert!(
        bytes[..32].iter().all(|value| *value == 0x45),
        "grown prefix is retained"
    );
    assert!(
        bytes[32..].iter().all(|value| *value == 0),
        "new capacity is zeroed"
    );
    let too_large = Layout::from_size_align(257, 128).expect("valid but over-budget layout");
    // SAFETY: new is the fitting current layout and this requests ordered growth.
    assert!(
        unsafe { allocator.grow(pointer, new, too_large) }.is_err(),
        "budget failure is recoverable"
    );
    // SAFETY: failed growth did not invalidate the still-owned 96-byte allocation.
    assert_eq!(unsafe { *pointer.as_ptr() }, 0x45);
    let small = Layout::from_size_align(16, 16).expect("valid smaller layout");
    // SAFETY: this uniquely owned block is shrunk with its exact current layout.
    let shrunk = unsafe { allocator.shrink(pointer, new, small) }.expect("shrink succeeds");
    let pointer: NonNull<u8> = shrunk.cast();
    // SAFETY: shrink retains the initialized 16-byte prefix.
    assert!(
        unsafe { slice::from_raw_parts(pointer.as_ptr(), 16) }
            .iter()
            .all(|v| *v == 0x45)
    );
    assert_eq!(buffer_pool_stats().live_bytes, 16);
    // SAFETY: sole ownership is released with the current fitting layout.
    unsafe { allocator.deallocate(pointer, small) };
    assert_eq!(
        (
            buffer_pool_stats().live_bytes,
            buffer_pool_stats().cached_bytes
        ),
        (0, 0)
    );

    reset_pool(128, 0, 0);
    let allocator = WorkerBufferAllocator::new(128);
    let old = Layout::from_size_align(32, 8).expect("valid small allocation");
    let block = allocator.allocate_zeroed(old).expect("fits");
    let pointer = block.cast();
    let peer = RetainedBuffer::<u8>::try_zeroed(48, 48).expect("another live owner fits");
    let new = Layout::from_size_align(64, 8).expect("valid growth layout");
    // SAFETY: old fits this live unique block, and new requests ordered growth.
    assert!(
        unsafe { allocator.grow(pointer, old, new) }.is_err(),
        "a replacement's temporary old+new capacity is bounded, even if final capacity would fit"
    );
    assert_eq!(buffer_pool_stats().live_bytes, 80);
    drop(peer);
    // SAFETY: failed growth retained the original allocation and fitting layout.
    unsafe { allocator.deallocate(pointer, old) };
}

#[test]
fn allocation_owners_can_move_without_invalidating_storage_and_drop_returns_it() {
    reset_pool(128, 128, 128);
    let mut original = RetainedBuffer::<u8>::try_zeroed(48, 48).expect("fits");
    original[7] = 19;
    let pointer = original.as_ptr();
    let moved = Some(original);
    let owner = moved.expect("owner moved into a container");
    assert_eq!(
        owner.as_ptr(),
        pointer,
        "moving ownership never relocates live storage"
    );
    assert_eq!(owner[7], 19);
    drop(owner);
    assert_eq!(
        (
            buffer_pool_stats().live_bytes,
            buffer_pool_stats().cached_bytes
        ),
        (0, 48)
    );
    trim_buffer_pool();
}

#[test]
fn cache_slot_and_byte_limits_stay_bounded_across_many_distinct_layouts() {
    reset_pool(4096, 128, 64);
    for length in 1..=64 {
        let owner = RetainedBuffer::<u8>::try_zeroed(length, 64).expect("fits");
        drop(owner);
        let stats = buffer_pool_stats();
        assert!(
            stats.cached_bytes <= 128,
            "cache capacity must stay bounded across sizes"
        );
        assert!(
            stats.cached_allocations <= 16,
            "fixed slots cannot become an unbounded map"
        );
        assert_eq!(stats.live_bytes, 0);
    }
    trim_buffer_pool();
}
