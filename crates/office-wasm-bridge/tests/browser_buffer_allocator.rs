#![cfg(target_arch = "wasm32")]

use js_sys::{
    Float64Array, Object, Promise, Reflect, Uint8Array, Uint16Array, Uint32Array, WebAssembly,
};
use office_wasm_bridge::{
    BoundaryCopyStats, BufferPoolLimits, ByteLeaseBuffer, RetainedBuffer, buffer_pool_stats,
    copy_bytes_in, copy_bytes_out, copy_indices_in, copy_numbers_in, copy_text_units_in,
    from_control, set_buffer_pool_limits, to_control, trim_buffer_pool, wasm_buffer_pool_metadata,
    wasm_configure_buffer_pool, yield_to_browser,
};
use wasm_bindgen::{JsCast, JsValue};
use wasm_bindgen_futures::JsFuture;
use wasm_bindgen_test::wasm_bindgen_test;

wasm_bindgen_test::wasm_bindgen_test_configure!(run_in_browser);

fn reset_pool() {
    assert_eq!(
        trim_buffer_pool().live_bytes,
        0,
        "test begins after all owners were released"
    );
    set_buffer_pool_limits(
        BufferPoolLimits::new(64 * 1024 * 1024, 16 * 1024 * 1024, 8 * 1024 * 1024)
            .expect("valid test limits"),
    )
    .expect("pool has no live buffers");
}

fn code(error: JsValue) -> String {
    let envelope = Reflect::get(&error, &JsValue::from_str("error")).expect("structured error");
    Reflect::get(&envelope, &JsValue::from_str("code"))
        .expect("stable code")
        .as_string()
        .expect("code is a string")
}

#[wasm_bindgen_test]
fn utf16_ingress_preserves_code_units_and_releases_the_managed_owner() {
    reset_pool();
    let mut transfer = BoundaryCopyStats::default();
    let source = Uint16Array::from(&[65, 0xD83D, 0xDE00, 0xD800, 66][..]);
    let before = buffer_pool_stats();
    assert_eq!(
        code(
            copy_text_units_in(&source.subarray(1, 4), 5, &mut transfer)
                .expect_err("three code units need six bytes")
        ),
        "WASM_MEMORY_LIMIT"
    );
    assert_eq!(
        buffer_pool_stats().allocation_requests,
        before.allocation_requests,
        "budget failure precedes allocation"
    );
    let units = copy_text_units_in(&source.subarray(1, 4), 6, &mut transfer)
        .expect("exact UTF-16 interval");
    assert!(
        units.is_managed(),
        "UTF-16 must use the stable custom allocator"
    );
    assert_eq!(
        units.as_ref(),
        &[0xD83D, 0xDE00, 0xD800],
        "copy preserves surrogate pairs and lone units"
    );
    assert_eq!((transfer.input_copies, transfer.input_bytes), (1, 6));
    assert_eq!(buffer_pool_stats().live_bytes, 6);
    source.set_index(1, 0);
    assert_eq!(units[0], 0xD83D, "owned input is independent");
    drop(units);
    assert_eq!(
        buffer_pool_stats().live_bytes,
        0,
        "final owner release returns managed storage"
    );
}

#[wasm_bindgen_test]
fn typed_ingress_keeps_one_copy_and_reuses_only_released_capacity() {
    reset_pool();
    let before = buffer_pool_stats();
    let mut transfer = BoundaryCopyStats::default();
    let source = Uint8Array::from(&[9, 2, 4, 6, 8][..]);
    let bytes = copy_bytes_in(&source.subarray(1, 4), 3, &mut transfer).expect("offset input fits");
    let values = copy_numbers_in(&Float64Array::from(&[1.5, 2.5][..]), 16, &mut transfer)
        .expect("numeric input fits");
    let indices = copy_indices_in(&Uint32Array::from(&[3, 5, 8][..]), 12, &mut transfer)
        .expect("index input fits");
    assert!(
        bytes.is_managed() && values.is_managed() && indices.is_managed(),
        "all typed ingress must actually use the custom allocator"
    );
    assert_eq!(bytes.as_ref(), &[2, 4, 6]);
    assert_eq!(values.as_ref(), &[1.5, 2.5]);
    assert_eq!(indices.as_ref(), &[3, 5, 8]);
    assert_eq!((transfer.input_copies, transfer.input_bytes), (3, 31));
    assert_eq!(transfer.rust_buffer_clones, 0);
    assert_eq!(buffer_pool_stats().live_bytes, 31);
    let output = copy_bytes_out(&bytes, &mut transfer).expect("independent output");
    let pointer = bytes.as_ptr();
    drop(bytes);
    let reused =
        copy_bytes_in(&source.subarray(1, 4), 3, &mut transfer).expect("same released layout");
    assert_eq!(
        reused.as_ptr(),
        pointer,
        "retained capacity is reused without an extra Rust copy"
    );
    assert_eq!(buffer_pool_stats().cache_hits - before.cache_hits, 1);
    drop(reused);
    drop(values);
    drop(indices);
    assert_eq!(trim_buffer_pool().live_bytes, 0);
    let memory: WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
    assert!(
        !Object::is(&output.buffer(), &memory.buffer()),
        "output never transfers linear memory"
    );
    memory.grow(0);
    assert_eq!(
        output.to_vec(),
        vec![2, 4, 6],
        "independent output survives release and growth"
    );
}

#[wasm_bindgen_test]
fn pooled_byte_owner_keeps_lease_guards_and_rebuilds_after_real_memory_growth() {
    reset_pool();
    let mut owner =
        ByteLeaseBuffer::new(Uint8Array::from(&[10, 20, 30][..]), 3).expect("managed byte owner");
    let metadata: serde_json::Value =
        from_control(owner.metadata().expect("unleased metadata")).expect("typed metadata");
    assert_eq!(metadata["allocator"], "rust-1.100-bounded-pool");
    assert_eq!(metadata["capacityBytes"], 3);
    let token = owner.begin_lease().expect("lease starts");
    let view = owner.lease_view(token).expect("live view");
    assert_eq!(
        code(owner.dispose().expect_err("active lease blocks disposal")),
        "WASM_LEASE_ACTIVE"
    );
    assert_eq!(
        code(
            owner
                .metadata()
                .expect_err("allocating metadata is blocked")
        ),
        "WASM_LEASE_ACTIVE"
    );
    assert_eq!(buffer_pool_stats().live_bytes, 3);
    assert_eq!(
        code(
            owner
                .take_vec()
                .expect_err("active lease preserves its owner")
        ),
        "WASM_LEASE_ACTIVE"
    );
    assert_eq!(buffer_pool_stats().live_bytes, 3);
    let memory: WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
    memory.grow(1);
    assert_eq!(
        view.length(),
        0,
        "old nonshared view is detached by memory.grow"
    );
    assert_eq!(
        code(owner.lease_view(token).expect_err("epoch changed")),
        "WASM_MEMORY_CHANGED"
    );
    owner
        .end_lease(token)
        .expect("ends stale epoch without freeing the owner");
    let token = owner.begin_lease().expect("fresh lease");
    assert_eq!(
        owner.lease_view(token).expect("rebuilt view").get_index(2),
        30
    );
    owner.end_lease(token).expect("release before disposing");
    owner.dispose().expect("returns block to bounded pool");
    assert_eq!(
        (
            buffer_pool_stats().live_bytes,
            buffer_pool_stats().cached_bytes
        ),
        (0, 3)
    );
    trim_buffer_pool();
}

#[wasm_bindgen_test]
fn unleased_byte_handoff_moves_storage_and_rejection_does_not_release_a_lease() {
    reset_pool();
    let before = buffer_pool_stats();
    let mut owner = ByteLeaseBuffer::new(Uint8Array::from(&[7, 11, 13, 17][..]), 4)
        .expect("managed byte owner");
    let token = owner.begin_lease().expect("live lease");
    let view = owner.lease_view(token).expect("original storage view");
    let pointer = view.byte_offset() as usize;
    assert_eq!(
        code(owner.take_vec().expect_err("cannot move an active lease")),
        "WASM_LEASE_ACTIVE"
    );
    assert_eq!(buffer_pool_stats().live_bytes, 4);
    owner
        .end_lease(token)
        .expect("owner survives failed handoff");
    drop(view);
    let values = owner.take_vec().expect("unleased ownership handoff");
    assert_eq!(
        values.as_ptr() as usize,
        pointer,
        "handoff has no payload copy"
    );
    assert_eq!(values, vec![7, 11, 13, 17]);
    assert_eq!(buffer_pool_stats().live_bytes, 0);
    assert_eq!(
        buffer_pool_stats().ownership_transfers - before.ownership_transfers,
        1
    );
    assert_eq!(
        code(
            owner
                .begin_lease()
                .expect_err("consumed owner cannot issue leases")
        ),
        "WASM_BUFFER_DISPOSED"
    );
    drop(values);
    trim_buffer_pool();
}

#[wasm_bindgen_test]
fn reused_ingress_initializes_every_byte_and_preserves_numeric_bit_patterns() {
    reset_pool();
    let mut transfer = BoundaryCopyStats::default();
    let dirty = copy_bytes_in(&Uint8Array::from(&[0xff; 513][..]), 513, &mut transfer)
        .expect("dirty previous payload");
    let pointer = dirty.as_ptr();
    drop(dirty);
    let expected: Vec<u8> = (0..513).map(|index| (index % 251) as u8).collect();
    let source = Uint8Array::from(expected.as_slice());
    let fresh = copy_bytes_in(&source, 513, &mut transfer).expect("one copy initializes storage");
    assert_eq!(
        fresh.as_ptr(),
        pointer,
        "exact-layout cache really reused storage"
    );
    assert_eq!(
        fresh.as_ref(),
        expected.as_slice(),
        "no previous byte survives ingress"
    );
    let numeric = [
        -0.0,
        f64::INFINITY,
        f64::NEG_INFINITY,
        f64::from_bits(0x7ff8_0000_0000_0042),
    ];
    let numbers = copy_numbers_in(&Float64Array::from(&numeric[..]), 32, &mut transfer)
        .expect("all numeric bit patterns initialize valid f64 values");
    for (actual, expected) in numbers.iter().zip(numeric) {
        assert_eq!(
            actual.to_bits(),
            expected.to_bits(),
            "TypedArray ingress preserves bits"
        );
    }
    let expected_indices = [0, u32::MAX, 0x8000_0000, 42];
    let indices = copy_indices_in(&Uint32Array::from(&expected_indices[..]), 16, &mut transfer)
        .expect("all index bits are initialized");
    assert_eq!(indices.as_ref(), &expected_indices);
    assert_eq!((transfer.input_copies, transfer.input_bytes), (4, 1074));
    assert_eq!(transfer.rust_buffer_clones, 0);
    drop(fresh);
    drop(numbers);
    drop(indices);
    assert_eq!(trim_buffer_pool().live_bytes, 0);
}

#[wasm_bindgen_test]
fn budget_and_linear_memory_alias_fail_before_any_input_copy_or_pool_allocation() {
    reset_pool();
    let source = Uint8Array::new_with_length(8);
    let before = buffer_pool_stats();
    let mut transfer = BoundaryCopyStats::default();
    assert_eq!(
        code(copy_bytes_in(&source, 7, &mut transfer).expect_err("over budget")),
        "WASM_MEMORY_LIMIT"
    );
    assert_eq!(transfer.input_bytes, 0);
    assert_eq!(
        buffer_pool_stats(),
        before,
        "early budget rejection cannot allocate storage"
    );
    let memory: WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
    let alias = Uint8Array::new(&memory.buffer());
    assert_eq!(
        code(
            copy_bytes_in(&alias.subarray(0, 2), 2, &mut transfer)
                .expect_err("linear memory cannot be copied through reentrant ingress")
        ),
        "WASM_INPUT_ALIAS"
    );
    assert_eq!(buffer_pool_stats(), before);
}

#[wasm_bindgen_test(async)]
async fn asynchronous_rejection_and_cancel_scope_release_the_actual_managed_owner() {
    reset_pool();
    async fn cancelled_task() -> Result<(), JsValue> {
        let mut owner =
            RetainedBuffer::<u8>::try_zeroed(4096, 4096).expect("bounded retained work");
        owner[0] = 37;
        yield_to_browser().await?;
        assert_eq!(
            owner[0], 37,
            "Rust ownership remains valid across a host task"
        );
        JsFuture::from(Promise::reject(&JsValue::from_str("cancelled"))).await?;
        Ok(())
    }
    let result = cancelled_task().await;
    assert!(
        result.is_err(),
        "cancellation/rejection prevents completion"
    );
    let after = buffer_pool_stats();
    assert_eq!((after.live_bytes, after.cached_bytes), (0, 4096));
    assert_eq!(trim_buffer_pool().cached_bytes, 0);
}

#[wasm_bindgen_test]
fn typed_configuration_rejects_unknown_fields_and_live_reclamation() {
    reset_pool();
    let owner = RetainedBuffer::<u8>::try_zeroed(32, 32).expect("live owner");
    let invalid = to_control(&serde_json::json!({"maxResidentBytes":31,
        "maxCachedBytes":0,"maxCachedBlockBytes":0}))
    .expect("valid control shape");
    assert_eq!(
        code(wasm_configure_buffer_pool(invalid).expect_err("below live capacity")),
        "WASM_MEMORY_LIMIT"
    );
    let unknown = to_control(&serde_json::json!({"maxResidentBytes":1024,
        "maxCachedBytes":0,"maxCachedBlockBytes":0,"extra":true}))
    .expect("unknown DTO field");
    assert!(
        wasm_configure_buffer_pool(unknown).is_err(),
        "unknown configuration fields are rejected"
    );
    let metadata: serde_json::Value =
        from_control(wasm_buffer_pool_metadata().expect("counter DTO"))
            .expect("structured pool counters");
    assert_eq!(metadata["liveBytes"], 32);
    drop(owner);
    trim_buffer_pool();
}
