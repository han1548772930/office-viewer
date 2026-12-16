/* @ts-self-types="./office_pdf.d.ts" */

export class ByteLeaseBuffer {
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        ByteLeaseBufferFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_byteleasebuffer_free(ptr, 0);
    }
    /**
     * Returns an opaque token usable only with this owner and lease lifetime.
     * It is not the numeric generation published by `metadata`.
     * @returns {number}
     */
    begin_lease() {
        const ret = wasm.byteleasebuffer_begin_lease(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] >>> 0;
    }
    /**
     * @returns {number}
     */
    get byte_length() {
        const ret = wasm.byteleasebuffer_byte_length(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] >>> 0;
    }
    /**
     * @returns {Uint8Array}
     */
    copy_bytes() {
        const ret = wasm.byteleasebuffer_copy_bytes(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    dispose() {
        const ret = wasm.byteleasebuffer_dispose(this.__wbg_ptr);
        if (ret[1]) {
            throw takeFromExternrefTable0(ret[0]);
        }
    }
    /**
     * @param {number} token
     */
    end_lease(token) {
        const ret = wasm.byteleasebuffer_end_lease(this.__wbg_ptr, token);
        if (ret[1]) {
            throw takeFromExternrefTable0(ret[0]);
        }
    }
    /**
     * Low-level synchronous lease. Keep this owner alive, never free/consume it
     * or re-enter allocating WASM while reading. After ANY memory.grow obtain
     * a fresh view. Public callers should prefer copy_bytes instead.
     * @param {number} token
     * @returns {Uint8Array}
     */
    lease_view(token) {
        const ret = wasm.byteleasebuffer_lease_view(this.__wbg_ptr, token);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.byteleasebuffer_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @param {Uint8Array} input
     * @param {number} maximum_bytes
     */
    constructor(input, maximum_bytes) {
        const ret = wasm.byteleasebuffer_new(input, maximum_bytes);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        this.__wbg_ptr = ret[0];
        ByteLeaseBufferFinalization.register(this, this.__wbg_ptr, this);
        return this;
    }
}
if (Symbol.dispose) ByteLeaseBuffer.prototype[Symbol.dispose] = ByteLeaseBuffer.prototype.free;

export class CanvasDomHost {
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        CanvasDomHostFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_canvasdomhost_free(ptr, 0);
    }
    dispose() {
        wasm.canvasdomhost_dispose(this.__wbg_ptr);
    }
    /**
     * @param {HTMLCanvasElement} canvas
     */
    constructor(canvas) {
        const ret = wasm.canvasdomhost_new(canvas);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        this.__wbg_ptr = ret[0];
        CanvasDomHostFinalization.register(this, this.__wbg_ptr, this);
        return this;
    }
    /**
     * The renderer still owns the backing store, GPU context and DPR. CSS
     * dimensions are independent of page geometry and editor content.
     * @param {number} width
     * @param {number} height
     */
    set_css_size(width, height) {
        const ret = wasm.canvasdomhost_set_css_size(this.__wbg_ptr, width, height);
        if (ret[1]) {
            throw takeFromExternrefTable0(ret[0]);
        }
    }
}
if (Symbol.dispose) CanvasDomHost.prototype[Symbol.dispose] = CanvasDomHost.prototype.free;

export class EditorInputHost {
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        EditorInputHostFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_editorinputhost_free(ptr, 0);
    }
    dispose() {
        const ret = wasm.editorinputhost_dispose(this.__wbg_ptr);
        if (ret[1]) {
            throw takeFromExternrefTable0(ret[0]);
        }
    }
    /**
     * Restores a logical session range, without making DOM value authoritative.
     * RefCell borrows end before focus because focus can synchronously re-enter.
     * @param {any} selection
     * @returns {boolean}
     */
    focus_and_select(selection) {
        const ret = wasm.editorinputhost_focus_and_select(this.__wbg_ptr, selection);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ret[0] !== 0;
    }
    /**
     * @param {any} element
     * @param {any} context
     */
    constructor(element, context) {
        const ret = wasm.editorinputhost_new(element, context);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        this.__wbg_ptr = ret[0];
        EditorInputHostFinalization.register(this, this.__wbg_ptr, this);
        return this;
    }
    /**
     * @returns {any}
     */
    status() {
        const ret = wasm.editorinputhost_status(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @param {any} context
     */
    update_context(context) {
        const ret = wasm.editorinputhost_update_context(this.__wbg_ptr, context);
        if (ret[1]) {
            throw takeFromExternrefTable0(ret[0]);
        }
    }
}
if (Symbol.dispose) EditorInputHost.prototype[Symbol.dispose] = EditorInputHost.prototype.free;

/**
 * Retains one bounded staging batch and the expanded WebGPU vertices per surface.
 */
export class WebGpuVertexBuffer {
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        WebGpuVertexBufferFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_webgpuvertexbuffer_free(ptr, 0);
    }
    /**
     * Expands a complete staging batch; invalid input leaves existing vertices intact.
     * @param {number} count
     * @param {number} width
     * @param {number} height
     */
    append(count, width, height) {
        const ret = wasm.webgpuvertexbuffer_append(this.__wbg_ptr, count, width, height);
        if (ret[1]) {
            throw takeFromExternrefTable0(ret[0]);
        }
    }
    /**
     * Bytes uploaded by the current frame; GPU upload is a separate copy boundary.
     * @returns {number}
     */
    byte_length() {
        const ret = wasm.webgpuvertexbuffer_byte_length(this.__wbg_ptr);
        return ret >>> 0;
    }
    /**
     * Creates the staging owner through the shared bounded buffer allocator.
     */
    constructor() {
        const ret = wasm.webgpuvertexbuffer_new();
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        this.__wbg_ptr = ret[0];
        WebGpuVertexBufferFinalization.register(this, this.__wbg_ptr, this);
        return this;
    }
    /**
     * Starts a new frame, retaining bounded vertex capacity for this surface.
     */
    reset() {
        wasm.webgpuvertexbuffer_reset(this.__wbg_ptr);
    }
    /**
     * Actual retained staging and vertex capacity, excluding JS/GPU resources.
     * @returns {number}
     */
    retained_bytes() {
        const ret = wasm.webgpuvertexbuffer_retained_bytes(this.__wbg_ptr);
        return ret >>> 0;
    }
    /**
     * Number of writable f64 elements, valid while this owner is live.
     * @returns {number}
     */
    staging_len() {
        const ret = wasm.webgpuvertexbuffer_staging_len(this.__wbg_ptr);
        return ret >>> 0;
    }
    /**
     * The host writes this region synchronously, refreshing its memory view
     * after every call that may allocate. The region belongs to this owner.
     * @returns {number}
     */
    staging_ptr() {
        const ret = wasm.webgpuvertexbuffer_staging_ptr(this.__wbg_ptr);
        return ret >>> 0;
    }
    /**
     * Called synchronously with the native queue belonging to the surface.
     * The queue must consume the view immediately, without retaining it or
     * re-entering this WASM instance. No view may survive upload or owner free.
     * @param {any} queue
     * @param {any} buffer
     */
    upload(queue, buffer) {
        const ret = wasm.webgpuvertexbuffer_upload(this.__wbg_ptr, queue, buffer);
        if (ret[1]) {
            throw takeFromExternrefTable0(ret[0]);
        }
    }
}
if (Symbol.dispose) WebGpuVertexBuffer.prototype[Symbol.dispose] = WebGpuVertexBuffer.prototype.free;

export function clear_native_pdf_source() {
    wasm.clear_native_pdf_source();
}

/**
 * Materialize the current authoring plan and copy one complete native page.
 * Both copy and assembly permissions are checked before cloning its graph.
 * @param {any} control
 * @param {Uint8Array | null | undefined} source
 * @param {any} plan
 * @param {number} index
 * @param {Uint8Array | null | undefined} images
 * @param {any} manifest
 * @param {Uint8Array | null} [password]
 * @returns {Promise<any>}
 */
export function copy_native_pdf(control, source, plan, index, images, manifest, password) {
    const val1 = +index;
    const ret = wasm.copy_native_pdf(control, isLikeNone(source) ? 0 : addToExternrefTable0(source), plan, val1, isLikeNone(images) ? 0 : addToExternrefTable0(images), manifest, isLikeNone(password) ? 0 : addToExternrefTable0(password));
    return ret;
}

/**
 * @param {any} control
 * @param {Uint8Array | null | undefined} source
 * @param {any} plan
 * @param {any} output
 * @param {Uint8Array | null | undefined} images
 * @param {any} manifest
 * @param {Uint8Array | null} [password]
 * @returns {Promise<any>}
 */
export function download_native_pdf(control, source, plan, output, images, manifest, password) {
    const ret = wasm.download_native_pdf(control, isLikeNone(source) ? 0 : addToExternrefTable0(source), plan, output, isLikeNone(images) ? 0 : addToExternrefTable0(images), manifest, isLikeNone(password) ? 0 : addToExternrefTable0(password));
    return ret;
}

/**
 * @param {any} control
 * @param {Uint8Array} source
 * @param {Uint8Array | null} [password]
 * @returns {Promise<any>}
 */
export function inspect_native_pdf(control, source, password) {
    const ret = wasm.inspect_native_pdf(control, source, isLikeNone(password) ? 0 : addToExternrefTable0(password));
    return ret;
}

/**
 * @param {any} control
 * @param {Uint8Array} source
 * @param {any} format
 * @returns {Promise<any>}
 */
export function inspect_native_pdf_image(control, source, format) {
    const ret = wasm.inspect_native_pdf_image(control, source, format);
    return ret;
}

/**
 * @param {any} control
 * @param {Uint8Array} source
 * @param {Uint8Array | null} [password]
 * @param {Uint8Array | null} [supplemental]
 * @returns {Promise<any>}
 */
export function inspect_native_pdf_signature_paths(control, source, password, supplemental) {
    const ret = wasm.inspect_native_pdf_signature_paths(control, source, isLikeNone(password) ? 0 : addToExternrefTable0(password), isLikeNone(supplemental) ? 0 : addToExternrefTable0(supplemental));
    return ret;
}

/**
 * @param {any} control
 * @param {Uint8Array} source
 * @param {Uint8Array | null} [password]
 * @returns {Promise<any>}
 */
export function inspect_native_pdf_signatures(control, source, password) {
    const ret = wasm.inspect_native_pdf_signatures(control, source, isLikeNone(password) ? 0 : addToExternrefTable0(password));
    return ret;
}

/**
 * @param {any} control
 * @param {any} input
 * @returns {Promise<any>}
 */
export function layout_native_pdf_content(control, input) {
    const ret = wasm.layout_native_pdf_content(control, input);
    return ret;
}

/**
 * @param {any} control
 * @param {Uint8Array | null | undefined} source
 * @param {any} plan
 * @param {Array<any>} additions
 * @param {number} index
 * @param {Uint8Array | null | undefined} images
 * @param {any} manifest
 * @param {Uint8Array | null} [password]
 * @returns {Promise<any>}
 */
export function merge_native_pdf(control, source, plan, additions, index, images, manifest, password) {
    const val1 = +index;
    const ret = wasm.merge_native_pdf(control, isLikeNone(source) ? 0 : addToExternrefTable0(source), plan, additions, val1, isLikeNone(images) ? 0 : addToExternrefTable0(images), manifest, isLikeNone(password) ? 0 : addToExternrefTable0(password));
    return ret;
}

/**
 * @returns {any}
 */
export function office_wasm_bridge_capabilities() {
    const ret = wasm.office_wasm_bridge_capabilities();
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return takeFromExternrefTable0(ret[0]);
}

/**
 * JavaScript entry point for the scoped browser/Worker macro-task scheduler.
 * @returns {Promise<void>}
 */
export function office_wasm_yield() {
    const ret = wasm.office_wasm_yield();
    return ret;
}

/**
 * @param {any} control
 * @param {Uint8Array} source
 * @param {any} request
 * @param {Uint8Array | null} [password]
 * @returns {Promise<any>}
 */
export function read_native_pdf_object_image(control, source, request, password) {
    const ret = wasm.read_native_pdf_object_image(control, source, request, isLikeNone(password) ? 0 : addToExternrefTable0(password));
    return ret;
}

/**
 * @param {any} control
 * @param {Uint8Array | null | undefined} source
 * @param {any} page
 * @param {Uint8Array | null | undefined} images
 * @param {any} manifest
 * @param {Uint8Array | null} [password]
 * @returns {Promise<any>}
 */
export function read_native_pdf_text(control, source, page, images, manifest, password) {
    const ret = wasm.read_native_pdf_text(control, isLikeNone(source) ? 0 : addToExternrefTable0(source), page, isLikeNone(images) ? 0 : addToExternrefTable0(images), manifest, isLikeNone(password) ? 0 : addToExternrefTable0(password));
    return ret;
}

/**
 * Read one unchanged page's text from the same parser used for its raster.
 * @param {any} control
 * @param {Uint8Array | null | undefined} source
 * @param {any} page
 * @param {string} key
 * @param {number} byte_length
 * @returns {Promise<any>}
 */
export function read_retained_native_pdf_text(control, source, page, key, byte_length) {
    const val2 = +byte_length;
    const ptr0 = passStringToWasm0(key, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
    const len0 = WASM_VECTOR_LEN;
    const ret = wasm.read_retained_native_pdf_text(control, isLikeNone(source) ? 0 : addToExternrefTable0(source), page, ptr0, len0, val2);
    return ret;
}

/**
 * Workers have no system font directories. Register the writer's bundled
 * faces before pdf_oxide caches its first font database for this instance.
 */
export function register_render_fonts() {
    wasm.register_render_fonts();
}

/**
 * @param {any} control
 * @param {Uint8Array | null | undefined} source
 * @param {any} input
 * @param {Uint8Array | null | undefined} images
 * @param {any} manifest
 * @param {Uint8Array | null} [password]
 * @returns {Promise<any>}
 */
export function render_native_pdf_page(control, source, input, images, manifest, password) {
    const ret = wasm.render_native_pdf_page(control, isLikeNone(source) ? 0 : addToExternrefTable0(source), input, isLikeNone(images) ? 0 : addToExternrefTable0(images), manifest, isLikeNone(password) ? 0 : addToExternrefTable0(password));
    return ret;
}

/**
 * Render successive unmodified pages from one owned parser in this Worker.
 * A warm call borrows the parser only during synchronous rendering.
 * @param {any} control
 * @param {Uint8Array | null | undefined} source
 * @param {any} input
 * @param {string} key
 * @param {number} byte_length
 * @returns {Promise<any>}
 */
export function render_retained_native_pdf_page(control, source, input, key, byte_length) {
    const val2 = +byte_length;
    const ptr0 = passStringToWasm0(key, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
    const len0 = WASM_VECTOR_LEN;
    const ret = wasm.render_retained_native_pdf_page(control, isLikeNone(source) ? 0 : addToExternrefTable0(source), input, ptr0, len0, val2);
    return ret;
}

/**
 * @param {any} control
 * @param {Uint8Array | null | undefined} source
 * @param {any} input
 * @param {Uint8Array | null | undefined} images
 * @param {any} manifest
 * @param {Uint8Array | null} [password]
 * @returns {Promise<any>}
 */
export function search_native_pdf(control, source, input, images, manifest, password) {
    const ret = wasm.search_native_pdf(control, isLikeNone(source) ? 0 : addToExternrefTable0(source), input, isLikeNone(images) ? 0 : addToExternrefTable0(images), manifest, isLikeNone(password) ? 0 : addToExternrefTable0(password));
    return ret;
}

/**
 * @param {any} control
 * @param {Uint8Array | null | undefined} source
 * @param {any} plan
 * @param {any} operation
 * @param {Uint8Array | null | undefined} images
 * @param {any} manifest
 * @param {Uint8Array | null} [password]
 * @param {Uint8Array | null} [opening_credential]
 * @param {Uint8Array | null} [owner_credential]
 * @returns {Promise<any>}
 */
export function transform_native_pdf(control, source, plan, operation, images, manifest, password, opening_credential, owner_credential) {
    const ret = wasm.transform_native_pdf(control, isLikeNone(source) ? 0 : addToExternrefTable0(source), plan, operation, isLikeNone(images) ? 0 : addToExternrefTable0(images), manifest, isLikeNone(password) ? 0 : addToExternrefTable0(password), isLikeNone(opening_credential) ? 0 : addToExternrefTable0(opening_credential), isLikeNone(owner_credential) ? 0 : addToExternrefTable0(owner_credential));
    return ret;
}

/**
 * Validate native font encoding and the expected replacement count without
 * returning a complete temporary PDF across the Worker boundary.
 * @param {any} control
 * @param {Uint8Array | null | undefined} source
 * @param {any} pages
 * @param {Uint8Array | null} [password]
 * @returns {Promise<any>}
 */
export function validate_native_pdf_text_edits(control, source, pages, password) {
    const ret = wasm.validate_native_pdf_text_edits(control, isLikeNone(source) ? 0 : addToExternrefTable0(source), pages, isLikeNone(password) ? 0 : addToExternrefTable0(password));
    return ret;
}

/**
 * Managed capacity and reuse counters for this WASM instance and thread.
 * @returns {any}
 */
export function wasm_buffer_pool_metadata() {
    const ret = wasm.wasm_buffer_pool_metadata();
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return takeFromExternrefTable0(ret[0]);
}

/**
 * Applies explicit capacity limits without changing ownership of live buffers.
 * @param {any} limits
 * @returns {any}
 */
export function wasm_configure_buffer_pool(limits) {
    const ret = wasm.wasm_configure_buffer_pool(limits);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return takeFromExternrefTable0(ret[0]);
}

/**
 * Releases unused cached blocks; live buffers and leases remain owned.
 * @returns {any}
 */
export function wasm_trim_buffer_pool() {
    const ret = wasm.wasm_trim_buffer_pool();
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return takeFromExternrefTable0(ret[0]);
}

/**
 * @param {any} control
 * @param {Uint8Array | null | undefined} source
 * @param {any} plan
 * @param {Uint8Array | null | undefined} images
 * @param {any} manifest
 * @param {Uint8Array | null} [password]
 * @param {boolean | null} [extraction]
 * @returns {Promise<any>}
 */
export function write_native_pdf(control, source, plan, images, manifest, password, extraction) {
    const ret = wasm.write_native_pdf(control, isLikeNone(source) ? 0 : addToExternrefTable0(source), plan, isLikeNone(images) ? 0 : addToExternrefTable0(images), manifest, isLikeNone(password) ? 0 : addToExternrefTable0(password), isLikeNone(extraction) ? 0xFFFFFF : extraction ? 1 : 0);
    return ret;
}
function __wbg_get_imports() {
    const import0 = {
        __proto__: null,
        __wbg_Error_208446807d0d1e30: function(arg0, arg1) {
            const ret = Error(getStringFromWasm0(arg0, arg1));
            return ret;
        },
        __wbg_Number_ff192a72a0dcdf6d: function(arg0) {
            const ret = Number(arg0);
            return ret;
        },
        __wbg_String_8564e559799eccda: function(arg0, arg1) {
            const ret = String(arg1);
            const ptr1 = passStringToWasm0(ret, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
            const len1 = WASM_VECTOR_LEN;
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 1, len1, true);
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 0, ptr1, true);
        },
        __wbg___wbindgen_bigint_get_as_i64_11da4b52cd0aedef: function(arg0, arg1) {
            const v = arg1;
            const ret = typeof(v) === 'bigint' ? v : undefined;
            getDataViewMemory0().setBigInt64((arg0 >>> 0) + 8 * 1, isLikeNone(ret) ? BigInt(0) : ret, true);
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 0, !isLikeNone(ret), true);
        },
        __wbg___wbindgen_boolean_get_4f1baf9a00be3c74: function(arg0) {
            const v = arg0;
            const ret = typeof(v) === 'boolean' ? v : undefined;
            return isLikeNone(ret) ? 0xFFFFFF : ret ? 1 : 0;
        },
        __wbg___wbindgen_debug_string_f249a2a76caa9a55: function(arg0, arg1) {
            const ret = debugString(arg1);
            const ptr1 = passStringToWasm0(ret, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
            const len1 = WASM_VECTOR_LEN;
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 1, len1, true);
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 0, ptr1, true);
        },
        __wbg___wbindgen_in_3f58a9d3b3a7eed2: function(arg0, arg1) {
            const ret = arg0 in arg1;
            return ret;
        },
        __wbg___wbindgen_is_bigint_5fa10641e039d3ef: function(arg0) {
            const ret = typeof(arg0) === 'bigint';
            return ret;
        },
        __wbg___wbindgen_is_function_741ff2bb612836f5: function(arg0) {
            const ret = typeof(arg0) === 'function';
            return ret;
        },
        __wbg___wbindgen_is_null_c22311b1cc228e3a: function(arg0) {
            const ret = arg0 === null;
            return ret;
        },
        __wbg___wbindgen_is_object_8b968c3ab8e96595: function(arg0) {
            const val = arg0;
            const ret = typeof(val) === 'object' && val !== null;
            return ret;
        },
        __wbg___wbindgen_is_string_fc456fee5d3317de: function(arg0) {
            const ret = typeof(arg0) === 'string';
            return ret;
        },
        __wbg___wbindgen_is_undefined_be5b34249ff1fc15: function(arg0) {
            const ret = arg0 === undefined;
            return ret;
        },
        __wbg___wbindgen_jsval_eq_38d7bfbe4cc84039: function(arg0, arg1) {
            const ret = arg0 === arg1;
            return ret;
        },
        __wbg___wbindgen_jsval_loose_eq_b2f214e2e4b30e36: function(arg0, arg1) {
            const ret = arg0 == arg1;
            return ret;
        },
        __wbg___wbindgen_memory_17a1178bc3328ea3: function() {
            const ret = wasm.memory;
            return ret;
        },
        __wbg___wbindgen_number_get_934b640d0889af78: function(arg0, arg1) {
            const obj = arg1;
            const ret = typeof(obj) === 'number' ? obj : undefined;
            getDataViewMemory0().setFloat64((arg0 >>> 0) + 8 * 1, isLikeNone(ret) ? 0 : ret, true);
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 0, !isLikeNone(ret), true);
        },
        __wbg___wbindgen_string_get_7ce8eee7fd327545: function(arg0, arg1) {
            const obj = arg1;
            const ret = typeof(obj) === 'string' ? obj : undefined;
            var ptr1 = isLikeNone(ret) ? 0 : passStringToWasm0(ret, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
            var len1 = WASM_VECTOR_LEN;
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 1, len1, true);
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 0, ptr1, true);
        },
        __wbg___wbindgen_throw_4c88d8bf264fd984: function(arg0, arg1) {
            throw new Error(getStringFromWasm0(arg0, arg1));
        },
        __wbg__wbg_cb_unref_09736879a3f67559: function(arg0) {
            arg0._wbg_cb_unref();
        },
        __wbg_activeElement_6c30fe7fda33ef51: function(arg0) {
            const ret = arg0.activeElement;
            return isLikeNone(ret) ? 0 : addToExternrefTable0(ret);
        },
        __wbg_activeElement_f9fa238dd2650f32: function(arg0) {
            const ret = arg0.activeElement;
            return isLikeNone(ret) ? 0 : addToExternrefTable0(ret);
        },
        __wbg_addEventListener_847fd86b8c33ec43: function() { return handleError(function (arg0, arg1, arg2, arg3) {
            arg0.addEventListener(getStringFromWasm0(arg1, arg2), arg3);
        }, arguments); },
        __wbg_allocate_bytes_ac6caf48d8d5f519: function() { return handleError(function (arg0) {
            const ret = new Uint8Array(arg0 >>> 0);
            return ret;
        }, arguments); },
        __wbg_buffer_0eaa216bac6b8749: function(arg0) {
            const ret = arg0.buffer;
            return ret;
        },
        __wbg_buffer_aca05a93c046db1a: function(arg0) {
            const ret = arg0.buffer;
            return ret;
        },
        __wbg_call_40b008ba32f73991: function() { return handleError(function (arg0, arg1) {
            const ret = arg0.call(arg1);
            return ret;
        }, arguments); },
        __wbg_call_a410eb4b59ed5965: function() { return handleError(function (arg0, arg1, arg2) {
            const ret = arg0.call(arg1, arg2);
            return ret;
        }, arguments); },
        __wbg_clearTimeout_d859c3fbfd863ce7: function(arg0, arg1) {
            arg0.clearTimeout(arg1);
        },
        __wbg_clearTimeout_fd2c5dfcf4c67f84: function(arg0, arg1) {
            arg0.clearTimeout(arg1);
        },
        __wbg_close_ba88eb9a9b3180c7: function(arg0) {
            arg0.close();
        },
        __wbg_done_57e08d0be6e30c02: function(arg0) {
            const ret = arg0.done;
            return ret;
        },
        __wbg_entries_7bb1459bd9b5c2b9: function(arg0) {
            const ret = Object.entries(arg0);
            return ret;
        },
        __wbg_focus_0a8d513ea5d8338e: function() { return handleError(function (arg0, arg1) {
            arg0.focus(arg1);
        }, arguments); },
        __wbg_getRandomValues_2dd18d196cda08aa: function() { return handleError(function (arg0, arg1) {
            globalThis.crypto.getRandomValues(getArrayU8FromWasm0(arg0, arg1));
        }, arguments); },
        __wbg_getRootNode_6de097189559981d: function(arg0) {
            const ret = arg0.getRootNode();
            return ret;
        },
        __wbg_get_635eea311fa1a291: function() { return handleError(function (arg0, arg1) {
            const ret = Reflect.get(arg0, arg1);
            return ret;
        }, arguments); },
        __wbg_get_d7176cfb76d71114: function(arg0, arg1) {
            const ret = arg0[arg1 >>> 0];
            return ret;
        },
        __wbg_get_unchecked_e6325ad374eff861: function(arg0, arg1) {
            const ret = arg0[arg1 >>> 0];
            return ret;
        },
        __wbg_instanceof_ArrayBuffer_12cdaa4161423e6b: function(arg0) {
            let result;
            try {
                result = arg0 instanceof ArrayBuffer;
            } catch (_) {
                result = false;
            }
            const ret = result;
            return ret;
        },
        __wbg_instanceof_HtmlInputElement_28751c98d77a5a65: function(arg0) {
            let result;
            try {
                result = arg0 instanceof HTMLInputElement;
            } catch (_) {
                result = false;
            }
            const ret = result;
            return ret;
        },
        __wbg_instanceof_HtmlTextAreaElement_37c6efee878106d5: function(arg0) {
            let result;
            try {
                result = arg0 instanceof HTMLTextAreaElement;
            } catch (_) {
                result = false;
            }
            const ret = result;
            return ret;
        },
        __wbg_instanceof_Map_0b4fc8b62e73f163: function(arg0) {
            let result;
            try {
                result = arg0 instanceof Map;
            } catch (_) {
                result = false;
            }
            const ret = result;
            return ret;
        },
        __wbg_instanceof_ShadowRoot_cd78159e03fed884: function(arg0) {
            let result;
            try {
                result = arg0 instanceof ShadowRoot;
            } catch (_) {
                result = false;
            }
            const ret = result;
            return ret;
        },
        __wbg_instanceof_Uint8Array_d7aeb0dcb3108fea: function(arg0) {
            let result;
            try {
                result = arg0 instanceof Uint8Array;
            } catch (_) {
                result = false;
            }
            const ret = result;
            return ret;
        },
        __wbg_instanceof_Window_5cf453f5639aa1a2: function(arg0) {
            let result;
            try {
                result = arg0 instanceof Window;
            } catch (_) {
                result = false;
            }
            const ret = result;
            return ret;
        },
        __wbg_instanceof_WorkerGlobalScope_a8f1cd8c19b6daec: function(arg0) {
            let result;
            try {
                result = arg0 instanceof WorkerGlobalScope;
            } catch (_) {
                result = false;
            }
            const ret = result;
            return ret;
        },
        __wbg_isArray_bcf1376d0d732d08: function(arg0) {
            const ret = Array.isArray(arg0);
            return ret;
        },
        __wbg_isConnected_c529655b02d009e7: function(arg0) {
            const ret = arg0.isConnected;
            return ret;
        },
        __wbg_isSafeInteger_1a35ba4d31e71d38: function(arg0) {
            const ret = Number.isSafeInteger(arg0);
            return ret;
        },
        __wbg_is_2248ff2b575d60c7: function(arg0, arg1) {
            const ret = Object.is(arg0, arg1);
            return ret;
        },
        __wbg_iterator_e4c5e8f68ada7b58: function() {
            const ret = Symbol.iterator;
            return ret;
        },
        __wbg_length_186163212ffe79c3: function(arg0) {
            const ret = arg0.length;
            return ret;
        },
        __wbg_length_b03a0fabb109b1e9: function(arg0) {
            const ret = arg0.length;
            return ret;
        },
        __wbg_new_13de428334042d26: function(arg0) {
            const ret = new Uint8Array(arg0);
            return ret;
        },
        __wbg_new_37eb45aaf5eeb820: function() {
            const ret = new Array();
            return ret;
        },
        __wbg_new_4f75c2b453083268: function() { return handleError(function () {
            const ret = new MessageChannel();
            return ret;
        }, arguments); },
        __wbg_new_7075786089b89c5e: function() {
            const ret = new Map();
            return ret;
        },
        __wbg_new_787b9fb330d55d78: function(arg0, arg1) {
            const ret = new Error(getStringFromWasm0(arg0, arg1));
            return ret;
        },
        __wbg_new_8a1847cd91d0d7fb: function(arg0, arg1) {
            const ret = new RangeError(getStringFromWasm0(arg0, arg1));
            return ret;
        },
        __wbg_new_ba40181b3f24ac80: function(arg0, arg1) {
            try {
                var state0 = {a: arg0, b: arg1};
                var cb0 = (arg0, arg1) => {
                    const a = state0.a;
                    state0.a = 0;
                    try {
                        return wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___js_sys_b86527dfd3d4f8f___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined___js_sys_b86527dfd3d4f8f___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined_______true_(a, state0.b, arg0, arg1);
                    } finally {
                        state0.a = a;
                    }
                };
                const ret = new Promise(cb0);
                return ret;
            } finally {
                state0.a = 0;
            }
        },
        __wbg_new_cd4348290afae586: function() {
            const ret = new Object();
            return ret;
        },
        __wbg_new_typed_e09da9dae6ee5935: function(arg0, arg1) {
            try {
                var state0 = {a: arg0, b: arg1};
                var cb0 = (arg0, arg1) => {
                    const a = state0.a;
                    state0.a = 0;
                    try {
                        return wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___js_sys_b86527dfd3d4f8f___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined___js_sys_b86527dfd3d4f8f___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined_______true_(a, state0.b, arg0, arg1);
                    } finally {
                        state0.a = a;
                    }
                };
                const ret = new Promise(cb0);
                return ret;
            } finally {
                state0.a = 0;
            }
        },
        __wbg_next_178c1651c11432b3: function(arg0) {
            const ret = arg0.next;
            return ret;
        },
        __wbg_next_af5ac6a08bb0a717: function() { return handleError(function (arg0) {
            const ret = arg0.next();
            return ret;
        }, arguments); },
        __wbg_ownerDocument_adefd47fd596fe80: function(arg0) {
            const ret = arg0.ownerDocument;
            return isLikeNone(ret) ? 0 : addToExternrefTable0(ret);
        },
        __wbg_port1_3496d05bb44c8f4e: function(arg0) {
            const ret = arg0.port1;
            return ret;
        },
        __wbg_port2_7bdd24b86c6fc95d: function(arg0) {
            const ret = arg0.port2;
            return ret;
        },
        __wbg_postMessage_56704f0f0cc1999c: function() { return handleError(function (arg0, arg1) {
            arg0.postMessage(arg1);
        }, arguments); },
        __wbg_probe_buffer_04e1ba1d7729158f: function() { return handleError(function (arg0, arg1, arg2) {
            const ret = new Uint8Array(arg0, arg1 >>> 0, arg2 >>> 0);
            return ret;
        }, arguments); },
        __wbg_prototypesetcall_13162965d1fe7aa3: function(arg0, arg1, arg2) {
            Uint8Array.prototype.set.call(getArrayU8FromWasm0(arg0, arg1), arg2);
        },
        __wbg_queueMicrotask_1e8503a8a690f0a3: function(arg0) {
            const ret = arg0.queueMicrotask;
            return ret;
        },
        __wbg_queueMicrotask_4a1a4d8dd332373b: function(arg0) {
            queueMicrotask(arg0);
        },
        __wbg_removeEventListener_4e20bd5fac3de092: function() { return handleError(function (arg0, arg1, arg2, arg3) {
            arg0.removeEventListener(getStringFromWasm0(arg1, arg2), arg3);
        }, arguments); },
        __wbg_resolve_dbf78ab4942478b0: function(arg0) {
            const ret = Promise.resolve(arg0);
            return ret;
        },
        __wbg_setProperty_3fe74e09d53acb0b: function() { return handleError(function (arg0, arg1, arg2, arg3, arg4) {
            arg0.setProperty(getStringFromWasm0(arg1, arg2), getStringFromWasm0(arg3, arg4));
        }, arguments); },
        __wbg_setSelectionRange_849f28aa6cf12f64: function() { return handleError(function (arg0, arg1, arg2, arg3, arg4) {
            arg0.setSelectionRange(arg1 >>> 0, arg2 >>> 0, getStringFromWasm0(arg3, arg4));
        }, arguments); },
        __wbg_setSelectionRange_a90dc6e7097b0a15: function() { return handleError(function (arg0, arg1, arg2, arg3, arg4) {
            arg0.setSelectionRange(arg1 >>> 0, arg2 >>> 0, getStringFromWasm0(arg3, arg4));
        }, arguments); },
        __wbg_setTimeout_7b54aa5f72cd7066: function() { return handleError(function (arg0, arg1, arg2) {
            const ret = arg0.setTimeout(arg1, arg2);
            return ret;
        }, arguments); },
        __wbg_setTimeout_9ef22b48643bd7de: function() { return handleError(function (arg0, arg1, arg2) {
            const ret = arg0.setTimeout(arg1, arg2);
            return ret;
        }, arguments); },
        __wbg_set_118fefd528ab0a79: function(arg0, arg1, arg2) {
            arg0.set(arg1, arg2 >>> 0);
        },
        __wbg_set_2793479888329cb6: function() { return handleError(function (arg0, arg1, arg2) {
            const ret = Reflect.set(arg0, arg1, arg2);
            return ret;
        }, arguments); },
        __wbg_set_8282f7e0d2d01336: function(arg0, arg1, arg2) {
            const ret = arg0.set(arg1, arg2);
            return ret;
        },
        __wbg_set_d2d33b52458e984a: function(arg0, arg1, arg2) {
            arg0[arg1 >>> 0] = arg2;
        },
        __wbg_set_e4b9a833d288759a: function(arg0, arg1, arg2) {
            arg0[arg1] = arg2;
        },
        __wbg_set_onmessage_5e09c5c5df17fb8b: function(arg0, arg1) {
            arg0.onmessage = arg1;
        },
        __wbg_set_prevent_scroll_1d8392770c4be456: function(arg0, arg1) {
            arg0.preventScroll = arg1 !== 0;
        },
        __wbg_start_519d7e0585a678a1: function(arg0) {
            arg0.start();
        },
        __wbg_static_accessor_GLOBAL_THIS_003ee833af9699fc: function() {
            const ret = typeof globalThis === 'undefined' ? undefined : globalThis;
            return isLikeNone(ret) ? 0 : addToExternrefTable0(ret);
        },
        __wbg_static_accessor_GLOBAL_e4293fb22cbe77da: function() {
            const ret = typeof global === 'undefined' ? undefined : global;
            return isLikeNone(ret) ? 0 : addToExternrefTable0(ret);
        },
        __wbg_static_accessor_SELF_53bb20457401453d: function() {
            const ret = typeof self === 'undefined' ? undefined : self;
            return isLikeNone(ret) ? 0 : addToExternrefTable0(ret);
        },
        __wbg_static_accessor_WINDOW_b5e0810bfecb7feb: function() {
            const ret = typeof window === 'undefined' ? undefined : window;
            return isLikeNone(ret) ? 0 : addToExternrefTable0(ret);
        },
        __wbg_style_f499e599ac70277f: function(arg0) {
            const ret = arg0.style;
            return ret;
        },
        __wbg_then_656f253a5dd7d8ea: function(arg0, arg1, arg2) {
            const ret = arg0.then(arg1, arg2);
            return ret;
        },
        __wbg_then_e3f7f2d365708be8: function(arg0, arg1) {
            const ret = arg0.then(arg1);
            return ret;
        },
        __wbg_value_df0a0e29a4d182fe: function(arg0, arg1) {
            const ret = arg1.value;
            const ptr1 = passStringToWasm0(ret, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
            const len1 = WASM_VECTOR_LEN;
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 1, len1, true);
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 0, ptr1, true);
        },
        __wbg_value_e0f328965e184931: function(arg0) {
            const ret = arg0.value;
            return ret;
        },
        __wbg_value_f61036dc298faa36: function(arg0, arg1) {
            const ret = arg1.value;
            const ptr1 = passStringToWasm0(ret, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
            const len1 = WASM_VECTOR_LEN;
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 1, len1, true);
            getDataViewMemory0().setInt32((arg0 >>> 0) + 4 * 0, ptr1, true);
        },
        __wbg_values_f55adc165fead356: function() { return handleError(function (arg0) {
            const ret = arg0.values();
            return ret;
        }, arguments); },
        __wbg_writeBuffer_91f5fdaa207fa89f: function() { return handleError(function (arg0, arg1, arg2, arg3) {
            arg0.writeBuffer(arg1, arg2 >>> 0, arg3);
        }, arguments); },
        __wbindgen_generic_0000000000000001: function(arg0, arg1) {
            // Cast intrinsic for `Closure(Closure { owned: true, function: Function { arguments: [Externref], shim_idx: 801, ret: Result(Unit), inner_ret: Some(Result(Unit)) }, mutable: true }) -> Externref`.
            const ret = makeMutClosure(arg0, arg1, wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___wasm_bindgen_b1843d16e3a03dbd___JsValue__core_6a51abefd5362b2___result__Result_____wasm_bindgen_b1843d16e3a03dbd___JsError___true_);
            return ret;
        },
        __wbindgen_generic_0000000000000002: function(arg0, arg1) {
            // Cast intrinsic for `Closure(Closure { owned: true, function: Function { arguments: [NamedExternref("Event")], shim_idx: 405, ret: Unit, inner_ret: Some(Unit) }, mutable: true }) -> Externref`.
            const ret = makeMutClosure(arg0, arg1, wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___web_sys_ea9390e72e40daed___features__gen_Event__Event______true_);
            return ret;
        },
        __wbindgen_generic_0000000000000003: function(arg0, arg1) {
            // Cast intrinsic for `Closure(Closure { owned: true, function: Function { arguments: [], shim_idx: 404, ret: Unit, inner_ret: Some(Unit) }, mutable: true }) -> Externref`.
            const ret = makeMutClosure(arg0, arg1, wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke_______true_);
            return ret;
        },
        __wbindgen_generic_0000000000000004: function(arg0) {
            // Cast intrinsic for `F64 -> Externref`.
            const ret = arg0;
            return ret;
        },
        __wbindgen_generic_0000000000000005: function(arg0) {
            // Cast intrinsic for `I64 -> Externref`.
            const ret = arg0;
            return ret;
        },
        __wbindgen_generic_0000000000000006: function(arg0, arg1) {
            // Cast intrinsic for `Ref(Slice(F32)) -> NamedExternref("Float32Array")`.
            const ret = getArrayF32FromWasm0(arg0, arg1);
            return ret;
        },
        __wbindgen_generic_0000000000000007: function(arg0, arg1) {
            // Cast intrinsic for `Ref(Slice(U8)) -> NamedExternref("Uint8Array")`.
            const ret = getArrayU8FromWasm0(arg0, arg1);
            return ret;
        },
        __wbindgen_generic_0000000000000008: function(arg0, arg1) {
            // Cast intrinsic for `Ref(String) -> Externref`.
            const ret = getStringFromWasm0(arg0, arg1);
            return ret;
        },
        __wbindgen_generic_0000000000000009: function(arg0) {
            // Cast intrinsic for `U64 -> Externref`.
            const ret = BigInt.asUintN(64, arg0);
            return ret;
        },
        __wbindgen_init_externref_table: function() {
            const table = wasm.__wbindgen_externrefs;
            table.set(0, undefined);
            table.set(1024, undefined);
            table.set(1025, null);
            table.set(1026, true);
            table.set(1027, false);
        },
    };
    return {
        __proto__: null,
        "./office_pdf_bg.js": import0,
    };
}

function wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke_______true_(arg0, arg1) {
    wasm.wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke_______true_(arg0, arg1);
}

function wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___web_sys_ea9390e72e40daed___features__gen_Event__Event______true_(arg0, arg1, arg2) {
    wasm.wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___web_sys_ea9390e72e40daed___features__gen_Event__Event______true_(arg0, arg1, arg2);
}

function wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___wasm_bindgen_b1843d16e3a03dbd___JsValue__core_6a51abefd5362b2___result__Result_____wasm_bindgen_b1843d16e3a03dbd___JsError___true_(arg0, arg1, arg2) {
    const ret = wasm.wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___wasm_bindgen_b1843d16e3a03dbd___JsValue__core_6a51abefd5362b2___result__Result_____wasm_bindgen_b1843d16e3a03dbd___JsError___true_(arg0, arg1, arg2);
    if (ret[1]) {
        throw takeFromExternrefTable0(ret[0]);
    }
}

function wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___js_sys_b86527dfd3d4f8f___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined___js_sys_b86527dfd3d4f8f___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined_______true_(arg0, arg1, arg2, arg3) {
    wasm.wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___js_sys_b86527dfd3d4f8f___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined___js_sys_b86527dfd3d4f8f___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined_______true_(arg0, arg1, arg2, arg3);
}

const ByteLeaseBufferFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_byteleasebuffer_free(ptr, 1));
const CanvasDomHostFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_canvasdomhost_free(ptr, 1));
const EditorInputHostFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_editorinputhost_free(ptr, 1));
const WebGpuVertexBufferFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_webgpuvertexbuffer_free(ptr, 1));

function addToExternrefTable0(obj) {
    const idx = wasm.__externref_table_alloc();
    wasm.__wbindgen_externrefs.set(idx, obj);
    return idx;
}

const CLOSURE_DTORS = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(state => wasm.__wbindgen_destroy_closure(state.a, state.b));

function debugString(val) {
    switch (typeof val) {
        // primitive types
        case 'number':
        case 'boolean':
        case 'undefined':
        return `${val}`;
        case 'string':
        return JSON.stringify(val);
        case 'bigint':
        return `${val}n`;
        case 'symbol':
        return val.description !== undefined
            ? `Symbol(${val.description})`
            : 'Symbol';
        case 'function':
        return typeof val.name === 'string' && val.name !== ''
            ? `Function(${val.name})`
            : 'Function';
        case 'object': {
            if (val === null) {
                return 'null';
            }
            // objects
            if (Array.isArray(val)) {
                return '[' + Array.from(val, debugString).join(', ') + ']';
            }
            // errors
            if (val instanceof Error) {
                return `${val.name}: ${val.message}\n${val.stack}`;
            }

            const toStringOutput = toString.call(val);
            // Test for built-in
            const className = /\[object ([^\]]+)\]/.exec(toStringOutput)?.[1];

            // Failed to match the standard '[object ClassName]'
            if (className === undefined) {
                return toStringOutput;
            }
            if (className === 'Object') {
                // we're a user defined class or Object
                // JSON.stringify avoids problems with cycles, and is generally much
                // easier than looping through ownProperties of `val`.
                try {
                    return 'Object(' + JSON.stringify(val) + ')';
                } catch (_) {
                    return 'Object';
                }
            }
            // TODO we could test for more things here, like `Set`s and `Map`s.
            return className;
        }
        // Per MDN: 'This list of values is exhaustive.'
        // https://developer.mozilla.org/en-US/docs/Web/JavaScript/Reference/Operators/typeof#description
    }
}

function getArrayF32FromWasm0(ptr, len) {
    ptr = ptr >>> 0;
    return getFloat32ArrayMemory0().subarray(ptr / 4, ptr / 4 + len);
}

function getArrayU8FromWasm0(ptr, len) {
    ptr = ptr >>> 0;
    return getUint8ArrayMemory0().subarray(ptr / 1, ptr / 1 + len);
}

let cachedDataViewMemory0 = null;
function getDataViewMemory0() {
    if (cachedDataViewMemory0 === null || cachedDataViewMemory0.buffer.detached === true || (cachedDataViewMemory0.buffer.detached === undefined && cachedDataViewMemory0.buffer !== wasm.memory.buffer)) {
        cachedDataViewMemory0 = new DataView(wasm.memory.buffer);
    }
    return cachedDataViewMemory0;
}

let cachedFloat32ArrayMemory0 = null;
function getFloat32ArrayMemory0() {
    if (cachedFloat32ArrayMemory0 === null || cachedFloat32ArrayMemory0.byteLength === 0) {
        cachedFloat32ArrayMemory0 = new Float32Array(wasm.memory.buffer);
    }
    return cachedFloat32ArrayMemory0;
}

function getStringFromWasm0(ptr, len) {
    ptr = ptr >>> 0;
    return decodeText(getUint8ArrayMemory0().subarray(ptr, ptr + len));
}

let cachedUint8ArrayMemory0 = null;
function getUint8ArrayMemory0() {
    if (cachedUint8ArrayMemory0 === null || cachedUint8ArrayMemory0.byteLength === 0) {
        cachedUint8ArrayMemory0 = new Uint8Array(wasm.memory.buffer);
    }
    return cachedUint8ArrayMemory0;
}

function handleError(f, args) {
    try {
        return f.apply(this, args);
    } catch (e) {
        const idx = addToExternrefTable0(e);
        wasm.__wbindgen_exn_store(idx);
    }
}

function isLikeNone(x) {
    return x === undefined || x === null;
}

function makeMutClosure(arg0, arg1, f) {
    const state = { a: arg0, b: arg1, cnt: 1 };
    const real = (...args) => {

        // First up with a closure we increment the internal reference
        // count. This ensures that the Rust closure environment won't
        // be deallocated while we're invoking it.
        state.cnt++;
        const a = state.a;
        state.a = 0;
        try {
            return f(a, state.b, ...args);
        } finally {
            state.a = a;
            real._wbg_cb_unref();
        }
    };
    real._wbg_cb_unref = () => {
        if (--state.cnt === 0) {
            wasm.__wbindgen_destroy_closure(state.a, state.b);
            state.a = 0;
            CLOSURE_DTORS.unregister(state);
        }
    };
    CLOSURE_DTORS.register(real, state, state);
    return real;
}

function passStringToWasm0(arg, malloc, realloc) {
    if (realloc === undefined) {
        const buf = cachedTextEncoder.encode(arg);
        const ptr = malloc(buf.length, 1) >>> 0;
        getUint8ArrayMemory0().subarray(ptr, ptr + buf.length).set(buf);
        WASM_VECTOR_LEN = buf.length;
        return ptr;
    }

    let len = arg.length;
    let ptr = malloc(len, 1) >>> 0;

    const mem = getUint8ArrayMemory0();

    let offset = 0;

    for (; offset < len; offset++) {
        const code = arg.charCodeAt(offset);
        if (code > 0x7F) break;
        mem[ptr + offset] = code;
    }
    if (offset !== len) {
        if (offset !== 0) {
            arg = arg.slice(offset);
        }
        ptr = realloc(ptr, len, len = offset + arg.length * 3, 1) >>> 0;
        const view = getUint8ArrayMemory0().subarray(ptr + offset, ptr + len);
        const ret = cachedTextEncoder.encodeInto(arg, view);

        offset += ret.written;
        ptr = realloc(ptr, len, offset, 1) >>> 0;
    }

    WASM_VECTOR_LEN = offset;
    return ptr;
}

function takeFromExternrefTable0(idx) {
    const value = wasm.__wbindgen_externrefs.get(idx);
    wasm.__externref_table_dealloc(idx);
    return value;
}

let cachedTextDecoder = new TextDecoder('utf-8', { ignoreBOM: true });
cachedTextDecoder.decode();
const MAX_SAFARI_DECODE_BYTES = 2146435072;
let numBytesDecoded = 0;
function decodeText(bytes) {
    numBytesDecoded += bytes.length;
    if (numBytesDecoded >= MAX_SAFARI_DECODE_BYTES) {
        cachedTextDecoder = new TextDecoder('utf-8', { ignoreBOM: true });
        cachedTextDecoder.decode();
        numBytesDecoded = bytes.length;
    }
    return cachedTextDecoder.decode(bytes);
}

const cachedTextEncoder = new TextEncoder();

if (!('encodeInto' in cachedTextEncoder)) {
    cachedTextEncoder.encodeInto = function (arg, view) {
        const buf = cachedTextEncoder.encode(arg);
        view.set(buf);
        return {
            read: arg.length,
            written: buf.length
        };
    };
}

let WASM_VECTOR_LEN = 0;

let wasmModule, wasmInstance, wasm;
function __wbg_finalize_init(instance, module) {
    wasmInstance = instance;
    wasm = instance.exports;
    wasmModule = module;
    cachedDataViewMemory0 = null;
    cachedFloat32ArrayMemory0 = null;
    cachedUint8ArrayMemory0 = null;
    wasm.__wbindgen_start();
    return wasm;
}

async function __wbg_load(module, imports) {
    if (typeof Response === 'function' && module instanceof Response) {
        if (!module.ok) {
            throw new Error(`failed to fetch Wasm: ${module.status} ${module.statusText} fetching '${module.url}'`);
        }

        if (typeof WebAssembly.instantiateStreaming === 'function') {
            try {
                return await WebAssembly.instantiateStreaming(module, imports);
            } catch (e) {
                const validResponse = expectedResponseType(module.type);

                if (validResponse && module.headers.get('Content-Type') !== 'application/wasm') {
                    console.warn("`WebAssembly.instantiateStreaming` failed because your server does not serve Wasm with `application/wasm` MIME type. Falling back to `WebAssembly.instantiate` which is slower. Original error:\n", e);

                } else { throw e; }
            }
        }

        const bytes = await module.arrayBuffer();
        return await WebAssembly.instantiate(bytes, imports);
    } else {
        const instance = await WebAssembly.instantiate(module, imports);

        if (instance instanceof WebAssembly.Instance) {
            return { instance, module };
        } else {
            return instance;
        }
    }

    function expectedResponseType(type) {
        switch (type) {
            case 'basic': case 'cors': case 'default': return true;
        }
        return false;
    }
}

function initSync(module) {
    if (wasm !== undefined) return wasm;


    if (module !== undefined) {
        if (Object.getPrototypeOf(module) === Object.prototype) {
            ({module} = module)
        } else {
            console.warn('using deprecated parameters for `initSync()`; pass a single object instead')
        }
    }

    const imports = __wbg_get_imports();
    if (!(module instanceof WebAssembly.Module)) {
        module = new WebAssembly.Module(module);
    }
    const instance = new WebAssembly.Instance(module, imports);
    return __wbg_finalize_init(instance, module);
}

let __wbg_init_promise;
async function __wbg_init(module_or_path) {
    if (wasm !== undefined) return wasm;
    if (__wbg_init_promise === undefined) {
        __wbg_init_promise = __wbg_init_once(module_or_path);
        __wbg_init_promise.catch(() => { __wbg_init_promise = undefined; });
    }
    return __wbg_init_promise;
}

async function __wbg_init_once(module_or_path) {

    if (module_or_path !== undefined) {
        if (Object.getPrototypeOf(module_or_path) === Object.prototype) {
            ({module_or_path} = module_or_path)
        } else {
            console.warn('using deprecated parameters for the initialization function; pass a single object instead')
        }
    }

    if (module_or_path === undefined) {
        module_or_path = new URL('office_pdf_bg.wasm', import.meta.url);
    }
    const imports = __wbg_get_imports();

    if (typeof module_or_path === 'string' || (typeof Request === 'function' && module_or_path instanceof Request) || (typeof URL === 'function' && module_or_path instanceof URL)) {
        module_or_path = fetch(module_or_path);
    }

    const { instance, module } = await __wbg_load(await module_or_path, imports);

    return __wbg_finalize_init(instance, module);
}

export { initSync, __wbg_init as default };
