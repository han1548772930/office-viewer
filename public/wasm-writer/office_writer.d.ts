/* tslint:disable */
/* eslint-disable */

export class ByteLeaseBuffer {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Returns an opaque token usable only with this owner and lease lifetime.
     * It is not the numeric generation published by `metadata`.
     */
    begin_lease(): number;
    copy_bytes(): Uint8Array;
    dispose(): void;
    end_lease(token: number): void;
    /**
     * Low-level synchronous lease. Keep this owner alive, never free/consume it
     * or re-enter allocating WASM while reading. After ANY memory.grow obtain
     * a fresh view. Public callers should prefer copy_bytes instead.
     */
    lease_view(token: number): Uint8Array;
    metadata(): any;
    constructor(input: Uint8Array, maximum_bytes: number);
    readonly byte_length: number;
}

export class CanvasDomHost {
    free(): void;
    [Symbol.dispose](): void;
    dispose(): void;
    constructor(canvas: HTMLCanvasElement);
    /**
     * The renderer still owns the backing store, GPU context and DPR. CSS
     * dimensions are independent of page geometry and editor content.
     */
    set_css_size(width: number, height: number): void;
}

export class EditorInputHost {
    free(): void;
    [Symbol.dispose](): void;
    dispose(): void;
    /**
     * Restores a logical session range, without making DOM value authoritative.
     * RefCell borrows end before focus because focus can synchronously re-enter.
     */
    focus_and_select(selection: any): boolean;
    constructor(element: any, context: any);
    status(): any;
    update_context(context: any): void;
}

export class ExportResult {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Safe default: one copy of the valid result region into an independent
     * transferable buffer. The retained Rust Vec is never cloned or transferred.
     */
    copy_bytes(): Uint8Array;
    metadata(): any;
}

export class PackageArchiveTimestampPreparation {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_request(): Uint8Array;
    /**
     * Consume the package once, including when the TSA returns an invalid response.
     */
    finish_archive_timestamp(reply: Uint8Array): ExportResult;
    /**
     * The retained size lets the Worker bound the network response while this owner lives.
     */
    retained_bytes(): number;
}

export class PackageSignaturePreparation {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_material(): Uint8Array;
    /**
     * Create one independent DER TSP request from the original signature.
     */
    create_timestamp_request(value: Uint8Array, nonce: Uint8Array): Uint8Array;
    /**
     * Consume the preparation once. Errors also release all retained package
     * state. The Worker verifies key/certificate matching before this call.
     */
    finish_signature(input: Uint8Array): ExportResult;
    /**
     * Consume the pending timestamp request and its retained native template.
     */
    finish_timestamped_signature(reply: Uint8Array): ExportResult;
    metadata(): any;
}

export class PdfWriter {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * The page buffer is copied once into WASM, then written into the retained
     * PDF stream. No linear-memory buffer or view escapes this owner.
     */
    append_page(page: any, input: Uint8Array): any;
    finish(): ExportResult;
    progress(): any;
}

export class SignatureEvidence {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_material(): Uint8Array;
    metadata(): any;
}

export class SignatureInspection {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * One safe outbound copy. The independent buffer is WebCrypto-owned across
     * await and transferable; it is never WebAssembly.Memory.buffer.
     */
    copy_material(): Uint8Array;
    metadata(): any;
}

export class SignaturePkcs12 {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_certificate(index: number): Uint8Array;
    copy_key(index: number): Uint8Array;
    metadata(): any;
}

export class SignaturePrivateKey {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_key(): Uint8Array;
    metadata(): any;
}

/**
 * Retains one bounded staging batch and the expanded WebGPU vertices per surface.
 */
export class WebGpuVertexBuffer {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Expands a complete staging batch; invalid input leaves existing vertices intact.
     */
    append(count: number, width: number, height: number): void;
    /**
     * Bytes uploaded by the current frame; GPU upload is a separate copy boundary.
     */
    byte_length(): number;
    /**
     * Creates the staging owner through the shared bounded buffer allocator.
     */
    constructor();
    /**
     * Starts a new frame, retaining bounded vertex capacity for this surface.
     */
    reset(): void;
    /**
     * Actual retained staging and vertex capacity, excluding JS/GPU resources.
     */
    retained_bytes(): number;
    /**
     * Number of writable f64 elements, valid while this owner is live.
     */
    staging_len(): number;
    /**
     * The host writes this region synchronously, refreshing its memory view
     * after every call that may allocate. The region belongs to this owner.
     */
    staging_ptr(): number;
    /**
     * Called synchronously with the native queue belonging to the surface.
     * The queue must consume the view immediately, without retaining it or
     * re-entering this WASM instance. No view may survive upload or owner free.
     */
    upload(queue: any, buffer: any): void;
}

export function create_pdf_writer_utf8(control: any, title: Uint8Array): PdfWriter;

export function create_signature_ocsp_query(control: any, query: any): SignatureEvidence;

export function decode_signature_pkcs12(input: Uint8Array, password: Uint8Array, control: any): Promise<SignaturePkcs12>;

export function decode_signature_private_key(input: Uint8Array, password: Uint8Array, control: any): Promise<SignaturePrivateKey>;

export function inspect_package_signatures_with_references(input: Uint8Array, control: any, reference_uris?: Array<any> | null, reference_sources?: Array<any> | null): Promise<SignatureInspection>;

export function inspect_signature_certificates(input: Uint8Array, control: any): Promise<SignatureInspection>;

export function inspect_signature_crl(input: Uint8Array, control: any, serials: any): Promise<SignatureEvidence>;

export function inspect_signature_ocsp(input: Uint8Array, control: any): Promise<SignatureEvidence>;

export function inspect_signature_timestamp(input: Uint8Array, signed_xml: Uint8Array, control: any, prehashed?: boolean | null, certificate_inputs?: Array<any> | null): Promise<SignatureEvidence>;

export function office_wasm_bridge_capabilities(): any;

/**
 * JavaScript entry point for the scoped browser/Worker macro-task scheduler.
 */
export function office_wasm_yield(): Promise<void>;

export function prepare_package_archive_timestamp_with_references(input: Uint8Array, nonce: Uint8Array, control: any, options: any, sources?: Array<any> | null, reference_uris?: Array<any> | null, reference_sources?: Array<any> | null): Promise<PackageArchiveTimestampPreparation>;

export function prepare_package_signature(input: Uint8Array, certificates: Uint8Array, control: any, options: any): Promise<PackageSignaturePreparation>;

export function remove_package_signatures(input: Uint8Array, control: any, options: any): Promise<ExportResult>;

/**
 * Managed capacity and reuse counters for this WASM instance and thread.
 */
export function wasm_buffer_pool_metadata(): any;

/**
 * Applies explicit capacity limits without changing ownership of live buffers.
 */
export function wasm_configure_buffer_pool(limits: any): any;

/**
 * Releases unused cached blocks; live buffers and leases remain owned.
 */
export function wasm_trim_buffer_pool(): any;

/**
 * Import a UTF-8 snapshot only after validating control and allocation budgets.
 * The JS buffer remains caller-owned; one fallible copy enters retained WASM
 * storage. JSON borrows that storage and never creates a second Rust String.
 */
export function write_office_utf8(kind: string, input: Uint8Array, control: any, options: any): Promise<ExportResult>;

export function write_ole_preview(input: Uint8Array, mime: string, control: any): Promise<ExportResult>;

export function writer_formats(): any;

export function writer_protocol_version(): number;

export type InitInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

export interface InitOutput {
    readonly memory: WebAssembly.Memory;
    readonly __wbg_byteleasebuffer_free: (a: number, b: number) => void;
    readonly __wbg_canvasdomhost_free: (a: number, b: number) => void;
    readonly __wbg_editorinputhost_free: (a: number, b: number) => void;
    readonly __wbg_exportresult_free: (a: number, b: number) => void;
    readonly __wbg_packagearchivetimestamppreparation_free: (a: number, b: number) => void;
    readonly __wbg_packagesignaturepreparation_free: (a: number, b: number) => void;
    readonly __wbg_pdfwriter_free: (a: number, b: number) => void;
    readonly __wbg_signatureevidence_free: (a: number, b: number) => void;
    readonly __wbg_signatureinspection_free: (a: number, b: number) => void;
    readonly __wbg_signaturepkcs12_free: (a: number, b: number) => void;
    readonly __wbg_signatureprivatekey_free: (a: number, b: number) => void;
    readonly __wbg_webgpuvertexbuffer_free: (a: number, b: number) => void;
    readonly byteleasebuffer_begin_lease: (a: number) => [number, number, number];
    readonly byteleasebuffer_byte_length: (a: number) => [number, number, number];
    readonly byteleasebuffer_copy_bytes: (a: number) => [number, number, number];
    readonly byteleasebuffer_dispose: (a: number) => [number, number];
    readonly byteleasebuffer_end_lease: (a: number, b: number) => [number, number];
    readonly byteleasebuffer_lease_view: (a: number, b: number) => [number, number, number];
    readonly byteleasebuffer_metadata: (a: number) => [number, number, number];
    readonly byteleasebuffer_new: (a: any, b: number) => [number, number, number];
    readonly canvasdomhost_dispose: (a: number) => void;
    readonly canvasdomhost_new: (a: any) => [number, number, number];
    readonly canvasdomhost_set_css_size: (a: number, b: number, c: number) => [number, number];
    readonly create_pdf_writer_utf8: (a: any, b: any) => [number, number, number];
    readonly create_signature_ocsp_query: (a: any, b: any) => [number, number, number];
    readonly decode_signature_pkcs12: (a: any, b: any, c: any) => any;
    readonly decode_signature_private_key: (a: any, b: any, c: any) => any;
    readonly editorinputhost_dispose: (a: number) => [number, number];
    readonly editorinputhost_focus_and_select: (a: number, b: any) => [number, number, number];
    readonly editorinputhost_new: (a: any, b: any) => [number, number, number];
    readonly editorinputhost_status: (a: number) => [number, number, number];
    readonly editorinputhost_update_context: (a: number, b: any) => [number, number];
    readonly exportresult_copy_bytes: (a: number) => [number, number, number];
    readonly exportresult_metadata: (a: number) => [number, number, number];
    readonly inspect_package_signatures_with_references: (a: any, b: any, c: number, d: number) => any;
    readonly inspect_signature_certificates: (a: any, b: any) => any;
    readonly inspect_signature_crl: (a: any, b: any, c: any) => any;
    readonly inspect_signature_ocsp: (a: any, b: any) => any;
    readonly inspect_signature_timestamp: (a: any, b: any, c: any, d: number, e: number) => any;
    readonly office_wasm_bridge_capabilities: () => [number, number, number];
    readonly office_wasm_yield: () => any;
    readonly packagearchivetimestamppreparation_copy_request: (a: number) => [number, number, number];
    readonly packagearchivetimestamppreparation_finish_archive_timestamp: (a: number, b: any) => [number, number, number];
    readonly packagearchivetimestamppreparation_retained_bytes: (a: number) => number;
    readonly packagesignaturepreparation_copy_material: (a: number) => [number, number, number];
    readonly packagesignaturepreparation_create_timestamp_request: (a: number, b: any, c: any) => [number, number, number];
    readonly packagesignaturepreparation_finish_signature: (a: number, b: any) => [number, number, number];
    readonly packagesignaturepreparation_finish_timestamped_signature: (a: number, b: any) => [number, number, number];
    readonly packagesignaturepreparation_metadata: (a: number) => [number, number, number];
    readonly pdfwriter_append_page: (a: number, b: any, c: any) => [number, number, number];
    readonly pdfwriter_finish: (a: number) => [number, number, number];
    readonly pdfwriter_progress: (a: number) => [number, number, number];
    readonly prepare_package_archive_timestamp_with_references: (a: any, b: any, c: any, d: any, e: number, f: number, g: number) => any;
    readonly prepare_package_signature: (a: any, b: any, c: any, d: any) => any;
    readonly remove_package_signatures: (a: any, b: any, c: any) => any;
    readonly signatureevidence_copy_material: (a: number) => [number, number, number];
    readonly signatureevidence_metadata: (a: number) => [number, number, number];
    readonly signatureinspection_copy_material: (a: number) => [number, number, number];
    readonly signatureinspection_metadata: (a: number) => [number, number, number];
    readonly signaturepkcs12_copy_certificate: (a: number, b: number) => [number, number, number];
    readonly signaturepkcs12_copy_key: (a: number, b: number) => [number, number, number];
    readonly signaturepkcs12_metadata: (a: number) => [number, number, number];
    readonly signatureprivatekey_copy_key: (a: number) => [number, number, number];
    readonly signatureprivatekey_metadata: (a: number) => [number, number, number];
    readonly wasm_buffer_pool_metadata: () => [number, number, number];
    readonly wasm_configure_buffer_pool: (a: any) => [number, number, number];
    readonly wasm_trim_buffer_pool: () => [number, number, number];
    readonly webgpuvertexbuffer_append: (a: number, b: number, c: number, d: number) => [number, number];
    readonly webgpuvertexbuffer_byte_length: (a: number) => number;
    readonly webgpuvertexbuffer_new: () => [number, number, number];
    readonly webgpuvertexbuffer_reset: (a: number) => void;
    readonly webgpuvertexbuffer_retained_bytes: (a: number) => number;
    readonly webgpuvertexbuffer_staging_len: (a: number) => number;
    readonly webgpuvertexbuffer_staging_ptr: (a: number) => number;
    readonly webgpuvertexbuffer_upload: (a: number, b: any, c: any) => [number, number];
    readonly write_office_utf8: (a: number, b: number, c: any, d: any, e: any) => any;
    readonly write_ole_preview: (a: any, b: number, c: number, d: any) => any;
    readonly writer_formats: () => [number, number, number];
    readonly writer_protocol_version: () => number;
    readonly wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___js_sys_66adf8fc7cd727f7___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined___js_sys_66adf8fc7cd727f7___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined_______true_: (a: number, b: number, c: any, d: any) => void;
    readonly wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___wasm_bindgen_b1843d16e3a03dbd___JsValue__core_6a51abefd5362b2___result__Result_____wasm_bindgen_b1843d16e3a03dbd___JsError___true_: (a: number, b: number, c: any) => [number, number];
    readonly wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___web_sys_40f0241c60f51efd___features__gen_Event__Event______true_: (a: number, b: number, c: any) => void;
    readonly wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke_______true_: (a: number, b: number) => void;
    readonly __wbindgen_malloc: (a: number, b: number) => number;
    readonly __wbindgen_realloc: (a: number, b: number, c: number, d: number) => number;
    readonly __wbindgen_free: (a: number, b: number, c: number) => void;
    readonly __externref_table_alloc: () => number;
    readonly __wbindgen_externrefs: WebAssembly.Table;
    readonly __wbindgen_exn_store: (a: number) => void;
    readonly __wbindgen_destroy_closure: (a: number, b: number) => void;
    readonly __externref_table_dealloc: (a: number) => void;
    readonly __wbindgen_start: () => void;
}

export type SyncInitInput = BufferSource | WebAssembly.Module;

/**
 * Instantiates the given `module`, which can either be bytes or
 * a precompiled `WebAssembly.Module`.
 *
 * @param {{ module: SyncInitInput }} module - Passing `SyncInitInput` directly is deprecated.
 *
 * @returns {InitOutput}
 */
export function initSync(module: { module: SyncInitInput } | SyncInitInput): InitOutput;

/**
 * If `module_or_path` is {RequestInfo} or {URL}, makes a request and
 * for everything else, calls `WebAssembly.instantiate` directly.
 *
 * @param {{ module_or_path: InitInput | Promise<InitInput> }} module_or_path - Passing `InitInput` directly is deprecated.
 *
 * @returns {Promise<InitOutput>}
 */
export default function __wbg_init (module_or_path?: { module_or_path: InitInput | Promise<InitInput> } | InitInput | Promise<InitInput>): Promise<InitOutput>;
