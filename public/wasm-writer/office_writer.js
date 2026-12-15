/* @ts-self-types="./office_writer.d.ts" */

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

export class ExportResult {
    static __wrap(ptr) {
        const obj = Object.create(ExportResult.prototype);
        obj.__wbg_ptr = ptr;
        ExportResultFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        ExportResultFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_exportresult_free(ptr, 0);
    }
    /**
     * Safe default: one copy of the valid result region into an independent
     * transferable buffer. The retained Rust Vec is never cloned or transferred.
     * @returns {Uint8Array}
     */
    copy_bytes() {
        const ret = wasm.exportresult_copy_bytes(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.exportresult_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) ExportResult.prototype[Symbol.dispose] = ExportResult.prototype.free;

export class PackageArchiveTimestampPreparation {
    static __wrap(ptr) {
        const obj = Object.create(PackageArchiveTimestampPreparation.prototype);
        obj.__wbg_ptr = ptr;
        PackageArchiveTimestampPreparationFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        PackageArchiveTimestampPreparationFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_packagearchivetimestamppreparation_free(ptr, 0);
    }
    /**
     * @returns {Uint8Array}
     */
    copy_request() {
        const ret = wasm.packagearchivetimestamppreparation_copy_request(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * Consume the package once, including when the TSA returns an invalid response.
     * @param {Uint8Array} reply
     * @returns {ExportResult}
     */
    finish_archive_timestamp(reply) {
        const ret = wasm.packagearchivetimestamppreparation_finish_archive_timestamp(this.__wbg_ptr, reply);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ExportResult.__wrap(ret[0]);
    }
    /**
     * The retained size lets the Worker bound the network response while this owner lives.
     * @returns {number}
     */
    retained_bytes() {
        const ret = wasm.packagearchivetimestamppreparation_retained_bytes(this.__wbg_ptr);
        return ret >>> 0;
    }
}
if (Symbol.dispose) PackageArchiveTimestampPreparation.prototype[Symbol.dispose] = PackageArchiveTimestampPreparation.prototype.free;

export class PackageSignaturePreparation {
    static __wrap(ptr) {
        const obj = Object.create(PackageSignaturePreparation.prototype);
        obj.__wbg_ptr = ptr;
        PackageSignaturePreparationFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        PackageSignaturePreparationFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_packagesignaturepreparation_free(ptr, 0);
    }
    /**
     * @returns {Uint8Array}
     */
    copy_material() {
        const ret = wasm.packagesignaturepreparation_copy_material(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * Create one independent DER TSP request from the original signature.
     * @param {Uint8Array} value
     * @param {Uint8Array} nonce
     * @returns {Uint8Array}
     */
    create_timestamp_request(value, nonce) {
        const ret = wasm.packagesignaturepreparation_create_timestamp_request(this.__wbg_ptr, value, nonce);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * Consume the preparation once. Errors also release all retained package
     * state. The Worker verifies key/certificate matching before this call.
     * @param {Uint8Array} input
     * @returns {ExportResult}
     */
    finish_signature(input) {
        const ret = wasm.packagesignaturepreparation_finish_signature(this.__wbg_ptr, input);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ExportResult.__wrap(ret[0]);
    }
    /**
     * Consume the pending timestamp request and its retained native template.
     * @param {Uint8Array} reply
     * @returns {ExportResult}
     */
    finish_timestamped_signature(reply) {
        const ret = wasm.packagesignaturepreparation_finish_timestamped_signature(this.__wbg_ptr, reply);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ExportResult.__wrap(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.packagesignaturepreparation_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) PackageSignaturePreparation.prototype[Symbol.dispose] = PackageSignaturePreparation.prototype.free;

export class PdfWriter {
    static __wrap(ptr) {
        const obj = Object.create(PdfWriter.prototype);
        obj.__wbg_ptr = ptr;
        PdfWriterFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        PdfWriterFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_pdfwriter_free(ptr, 0);
    }
    /**
     * The page buffer is copied once into WASM, then written into the retained
     * PDF stream. No linear-memory buffer or view escapes this owner.
     * @param {any} page
     * @param {Uint8Array} input
     * @returns {any}
     */
    append_page(page, input) {
        const ret = wasm.pdfwriter_append_page(this.__wbg_ptr, page, input);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {ExportResult}
     */
    finish() {
        const ret = wasm.pdfwriter_finish(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return ExportResult.__wrap(ret[0]);
    }
    /**
     * @returns {any}
     */
    progress() {
        const ret = wasm.pdfwriter_progress(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) PdfWriter.prototype[Symbol.dispose] = PdfWriter.prototype.free;

export class SignatureEvidence {
    static __wrap(ptr) {
        const obj = Object.create(SignatureEvidence.prototype);
        obj.__wbg_ptr = ptr;
        SignatureEvidenceFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        SignatureEvidenceFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_signatureevidence_free(ptr, 0);
    }
    /**
     * @returns {Uint8Array}
     */
    copy_material() {
        const ret = wasm.signatureevidence_copy_material(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.signatureevidence_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) SignatureEvidence.prototype[Symbol.dispose] = SignatureEvidence.prototype.free;

export class SignatureInspection {
    static __wrap(ptr) {
        const obj = Object.create(SignatureInspection.prototype);
        obj.__wbg_ptr = ptr;
        SignatureInspectionFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        SignatureInspectionFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_signatureinspection_free(ptr, 0);
    }
    /**
     * One safe outbound copy. The independent buffer is WebCrypto-owned across
     * await and transferable; it is never WebAssembly.Memory.buffer.
     * @returns {Uint8Array}
     */
    copy_material() {
        const ret = wasm.signatureinspection_copy_material(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.signatureinspection_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) SignatureInspection.prototype[Symbol.dispose] = SignatureInspection.prototype.free;

export class SignaturePkcs12 {
    static __wrap(ptr) {
        const obj = Object.create(SignaturePkcs12.prototype);
        obj.__wbg_ptr = ptr;
        SignaturePkcs12Finalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        SignaturePkcs12Finalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_signaturepkcs12_free(ptr, 0);
    }
    /**
     * @param {number} index
     * @returns {Uint8Array}
     */
    copy_certificate(index) {
        const ret = wasm.signaturepkcs12_copy_certificate(this.__wbg_ptr, index);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @param {number} index
     * @returns {Uint8Array}
     */
    copy_key(index) {
        const ret = wasm.signaturepkcs12_copy_key(this.__wbg_ptr, index);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.signaturepkcs12_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) SignaturePkcs12.prototype[Symbol.dispose] = SignaturePkcs12.prototype.free;

export class SignaturePrivateKey {
    static __wrap(ptr) {
        const obj = Object.create(SignaturePrivateKey.prototype);
        obj.__wbg_ptr = ptr;
        SignaturePrivateKeyFinalization.register(obj, obj.__wbg_ptr, obj);
        return obj;
    }
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        SignaturePrivateKeyFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_signatureprivatekey_free(ptr, 0);
    }
    /**
     * @returns {Uint8Array}
     */
    copy_key() {
        const ret = wasm.signatureprivatekey_copy_key(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
    /**
     * @returns {any}
     */
    metadata() {
        const ret = wasm.signatureprivatekey_metadata(this.__wbg_ptr);
        if (ret[2]) {
            throw takeFromExternrefTable0(ret[1]);
        }
        return takeFromExternrefTable0(ret[0]);
    }
}
if (Symbol.dispose) SignaturePrivateKey.prototype[Symbol.dispose] = SignaturePrivateKey.prototype.free;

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

/**
 * @param {any} control
 * @param {Uint8Array} title
 * @returns {PdfWriter}
 */
export function create_pdf_writer_utf8(control, title) {
    const ret = wasm.create_pdf_writer_utf8(control, title);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return PdfWriter.__wrap(ret[0]);
}

/**
 * @param {any} control
 * @param {any} query
 * @returns {SignatureEvidence}
 */
export function create_signature_ocsp_query(control, query) {
    const ret = wasm.create_signature_ocsp_query(control, query);
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return SignatureEvidence.__wrap(ret[0]);
}

/**
 * @param {Uint8Array} input
 * @param {Uint8Array} password
 * @param {any} control
 * @returns {Promise<SignaturePkcs12>}
 */
export function decode_signature_pkcs12(input, password, control) {
    const ret = wasm.decode_signature_pkcs12(input, password, control);
    return ret;
}

/**
 * @param {Uint8Array} input
 * @param {Uint8Array} password
 * @param {any} control
 * @returns {Promise<SignaturePrivateKey>}
 */
export function decode_signature_private_key(input, password, control) {
    const ret = wasm.decode_signature_private_key(input, password, control);
    return ret;
}

/**
 * @param {Uint8Array} input
 * @param {any} control
 * @param {Array<any> | null} [reference_uris]
 * @param {Array<any> | null} [reference_sources]
 * @returns {Promise<SignatureInspection>}
 */
export function inspect_package_signatures_with_references(input, control, reference_uris, reference_sources) {
    const ret = wasm.inspect_package_signatures_with_references(input, control, isLikeNone(reference_uris) ? 0 : addToExternrefTable0(reference_uris), isLikeNone(reference_sources) ? 0 : addToExternrefTable0(reference_sources));
    return ret;
}

/**
 * @param {Uint8Array} input
 * @param {any} control
 * @returns {Promise<SignatureInspection>}
 */
export function inspect_signature_certificates(input, control) {
    const ret = wasm.inspect_signature_certificates(input, control);
    return ret;
}

/**
 * @param {Uint8Array} input
 * @param {any} control
 * @param {any} serials
 * @returns {Promise<SignatureEvidence>}
 */
export function inspect_signature_crl(input, control, serials) {
    const ret = wasm.inspect_signature_crl(input, control, serials);
    return ret;
}

/**
 * @param {Uint8Array} input
 * @param {any} control
 * @returns {Promise<SignatureEvidence>}
 */
export function inspect_signature_ocsp(input, control) {
    const ret = wasm.inspect_signature_ocsp(input, control);
    return ret;
}

/**
 * @param {Uint8Array} input
 * @param {Uint8Array} signed_xml
 * @param {any} control
 * @param {boolean | null} [prehashed]
 * @param {Array<any> | null} [certificate_inputs]
 * @returns {Promise<SignatureEvidence>}
 */
export function inspect_signature_timestamp(input, signed_xml, control, prehashed, certificate_inputs) {
    const ret = wasm.inspect_signature_timestamp(input, signed_xml, control, isLikeNone(prehashed) ? 0xFFFFFF : prehashed ? 1 : 0, isLikeNone(certificate_inputs) ? 0 : addToExternrefTable0(certificate_inputs));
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
 * @param {Uint8Array} input
 * @param {Uint8Array} nonce
 * @param {any} control
 * @param {any} options
 * @param {Array<any> | null} [sources]
 * @param {Array<any> | null} [reference_uris]
 * @param {Array<any> | null} [reference_sources]
 * @returns {Promise<PackageArchiveTimestampPreparation>}
 */
export function prepare_package_archive_timestamp_with_references(input, nonce, control, options, sources, reference_uris, reference_sources) {
    const ret = wasm.prepare_package_archive_timestamp_with_references(input, nonce, control, options, isLikeNone(sources) ? 0 : addToExternrefTable0(sources), isLikeNone(reference_uris) ? 0 : addToExternrefTable0(reference_uris), isLikeNone(reference_sources) ? 0 : addToExternrefTable0(reference_sources));
    return ret;
}

/**
 * @param {Uint8Array} input
 * @param {Uint8Array} certificates
 * @param {any} control
 * @param {any} options
 * @returns {Promise<PackageSignaturePreparation>}
 */
export function prepare_package_signature(input, certificates, control, options) {
    const ret = wasm.prepare_package_signature(input, certificates, control, options);
    return ret;
}

/**
 * @param {Uint8Array} input
 * @param {any} control
 * @param {any} options
 * @returns {Promise<ExportResult>}
 */
export function remove_package_signatures(input, control, options) {
    const ret = wasm.remove_package_signatures(input, control, options);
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
 * Import a UTF-8 snapshot only after validating control and allocation budgets.
 * The JS buffer remains caller-owned; one fallible copy enters retained WASM
 * storage. JSON borrows that storage and never creates a second Rust String.
 * @param {string} kind
 * @param {Uint8Array} input
 * @param {any} control
 * @param {any} options
 * @returns {Promise<ExportResult>}
 */
export function write_office_utf8(kind, input, control, options) {
    const ptr0 = passStringToWasm0(kind, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
    const len0 = WASM_VECTOR_LEN;
    const ret = wasm.write_office_utf8(ptr0, len0, input, control, options);
    return ret;
}

/**
 * @param {Uint8Array} input
 * @param {string} mime
 * @param {any} control
 * @returns {Promise<ExportResult>}
 */
export function write_ole_preview(input, mime, control) {
    const ptr0 = passStringToWasm0(mime, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
    const len0 = WASM_VECTOR_LEN;
    const ret = wasm.write_ole_preview(input, ptr0, len0, control);
    return ret;
}

/**
 * @returns {any}
 */
export function writer_formats() {
    const ret = wasm.writer_formats();
    if (ret[2]) {
        throw takeFromExternrefTable0(ret[1]);
    }
    return takeFromExternrefTable0(ret[0]);
}

/**
 * @returns {number}
 */
export function writer_protocol_version() {
    const ret = wasm.writer_protocol_version();
    return ret >>> 0;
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
        __wbg___wbindgen_is_bigint_5fa10641e039d3ef: function(arg0) {
            const ret = typeof(arg0) === 'bigint';
            return ret;
        },
        __wbg___wbindgen_is_function_741ff2bb612836f5: function(arg0) {
            const ret = typeof(arg0) === 'function';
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
        __wbg_exportresult_new: function(arg0) {
            const ret = ExportResult.__wrap(arg0);
            return ret;
        },
        __wbg_focus_0a8d513ea5d8338e: function() { return handleError(function (arg0, arg1) {
            arg0.focus(arg1);
        }, arguments); },
        __wbg_getRandomValues_8b6f1f663e6f188d: function() { return handleError(function (arg0, arg1) {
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
        __wbg_length_e83e819f48c774e4: function(arg0) {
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
                        return wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___js_sys_66adf8fc7cd727f7___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined___js_sys_66adf8fc7cd727f7___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined_______true_(a, state0.b, arg0, arg1);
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
                        return wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___js_sys_66adf8fc7cd727f7___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined___js_sys_66adf8fc7cd727f7___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined_______true_(a, state0.b, arg0, arg1);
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
        __wbg_packagearchivetimestamppreparation_new: function(arg0) {
            const ret = PackageArchiveTimestampPreparation.__wrap(arg0);
            return ret;
        },
        __wbg_packagesignaturepreparation_new: function(arg0) {
            const ret = PackageSignaturePreparation.__wrap(arg0);
            return ret;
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
        __wbg_signatureevidence_new: function(arg0) {
            const ret = SignatureEvidence.__wrap(arg0);
            return ret;
        },
        __wbg_signatureinspection_new: function(arg0) {
            const ret = SignatureInspection.__wrap(arg0);
            return ret;
        },
        __wbg_signaturepkcs12_new: function(arg0) {
            const ret = SignaturePkcs12.__wrap(arg0);
            return ret;
        },
        __wbg_signatureprivatekey_new: function(arg0) {
            const ret = SignaturePrivateKey.__wrap(arg0);
            return ret;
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
            // Cast intrinsic for `Closure(Closure { owned: true, function: Function { arguments: [Externref], shim_idx: 887, ret: Result(Unit), inner_ret: Some(Result(Unit)) }, mutable: true }) -> Externref`.
            const ret = makeMutClosure(arg0, arg1, wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___wasm_bindgen_b1843d16e3a03dbd___JsValue__core_6a51abefd5362b2___result__Result_____wasm_bindgen_b1843d16e3a03dbd___JsError___true_);
            return ret;
        },
        __wbindgen_generic_0000000000000002: function(arg0, arg1) {
            // Cast intrinsic for `Closure(Closure { owned: true, function: Function { arguments: [NamedExternref("Event")], shim_idx: 629, ret: Unit, inner_ret: Some(Unit) }, mutable: true }) -> Externref`.
            const ret = makeMutClosure(arg0, arg1, wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___web_sys_40f0241c60f51efd___features__gen_Event__Event______true_);
            return ret;
        },
        __wbindgen_generic_0000000000000003: function(arg0, arg1) {
            // Cast intrinsic for `Closure(Closure { owned: true, function: Function { arguments: [], shim_idx: 628, ret: Unit, inner_ret: Some(Unit) }, mutable: true }) -> Externref`.
            const ret = makeMutClosure(arg0, arg1, wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke_______true_);
            return ret;
        },
        __wbindgen_generic_0000000000000004: function(arg0) {
            // Cast intrinsic for `F64 -> Externref`.
            const ret = arg0;
            return ret;
        },
        __wbindgen_generic_0000000000000005: function(arg0, arg1) {
            // Cast intrinsic for `Ref(Slice(F32)) -> NamedExternref("Float32Array")`.
            const ret = getArrayF32FromWasm0(arg0, arg1);
            return ret;
        },
        __wbindgen_generic_0000000000000006: function(arg0, arg1) {
            // Cast intrinsic for `Ref(Slice(U8)) -> NamedExternref("Uint8Array")`.
            const ret = getArrayU8FromWasm0(arg0, arg1);
            return ret;
        },
        __wbindgen_generic_0000000000000007: function(arg0, arg1) {
            // Cast intrinsic for `Ref(String) -> Externref`.
            const ret = getStringFromWasm0(arg0, arg1);
            return ret;
        },
        __wbindgen_generic_0000000000000008: function(arg0) {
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
        "./office_writer_bg.js": import0,
    };
}

function wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke_______true_(arg0, arg1) {
    wasm.wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke_______true_(arg0, arg1);
}

function wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___web_sys_40f0241c60f51efd___features__gen_Event__Event______true_(arg0, arg1, arg2) {
    wasm.wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___web_sys_40f0241c60f51efd___features__gen_Event__Event______true_(arg0, arg1, arg2);
}

function wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___wasm_bindgen_b1843d16e3a03dbd___JsValue__core_6a51abefd5362b2___result__Result_____wasm_bindgen_b1843d16e3a03dbd___JsError___true_(arg0, arg1, arg2) {
    const ret = wasm.wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___wasm_bindgen_b1843d16e3a03dbd___JsValue__core_6a51abefd5362b2___result__Result_____wasm_bindgen_b1843d16e3a03dbd___JsError___true_(arg0, arg1, arg2);
    if (ret[1]) {
        throw takeFromExternrefTable0(ret[0]);
    }
}

function wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___js_sys_66adf8fc7cd727f7___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined___js_sys_66adf8fc7cd727f7___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined_______true_(arg0, arg1, arg2, arg3) {
    wasm.wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___js_sys_66adf8fc7cd727f7___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined___js_sys_66adf8fc7cd727f7___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined_______true_(arg0, arg1, arg2, arg3);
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
const ExportResultFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_exportresult_free(ptr, 1));
const PackageArchiveTimestampPreparationFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_packagearchivetimestamppreparation_free(ptr, 1));
const PackageSignaturePreparationFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_packagesignaturepreparation_free(ptr, 1));
const PdfWriterFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_pdfwriter_free(ptr, 1));
const SignatureEvidenceFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_signatureevidence_free(ptr, 1));
const SignatureInspectionFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_signatureinspection_free(ptr, 1));
const SignaturePkcs12Finalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_signaturepkcs12_free(ptr, 1));
const SignaturePrivateKeyFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_signatureprivatekey_free(ptr, 1));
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
        module_or_path = new URL('office_writer_bg.wasm', import.meta.url);
    }
    const imports = __wbg_get_imports();

    if (typeof module_or_path === 'string' || (typeof Request === 'function' && module_or_path instanceof Request) || (typeof URL === 'function' && module_or_path instanceof URL)) {
        module_or_path = fetch(module_or_path);
    }

    const { instance, module } = await __wbg_load(await module_or_path, imports);

    return __wbg_finalize_init(instance, module);
}

export { initSync, __wbg_init as default };
