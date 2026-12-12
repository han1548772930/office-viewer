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

export function normalize_document_snapshot(bytes: Uint8Array, control: any): Promise<any>;

export function office_wasm_bridge_capabilities(): any;

/**
 * JavaScript entry point for the scoped browser/Worker macro-task scheduler.
 */
export function office_wasm_yield(): Promise<void>;

export function parse_document(bytes: Uint8Array, file_name: string, control: any): Promise<any>;

export function parse_excel(bytes: Uint8Array, file_name: string, control: any): Promise<any>;

export function parse_office(bytes: Uint8Array, file_name: string, control: any): Promise<any>;

export function parser_protocol_version(): number;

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

export type InitInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

export interface InitOutput {
    readonly memory: WebAssembly.Memory;
    readonly __wbg_byteleasebuffer_free: (a: number, b: number) => void;
    readonly __wbg_canvasdomhost_free: (a: number, b: number) => void;
    readonly __wbg_editorinputhost_free: (a: number, b: number) => void;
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
    readonly editorinputhost_dispose: (a: number) => [number, number];
    readonly editorinputhost_focus_and_select: (a: number, b: any) => [number, number, number];
    readonly editorinputhost_new: (a: any, b: any) => [number, number, number];
    readonly editorinputhost_status: (a: number) => [number, number, number];
    readonly editorinputhost_update_context: (a: number, b: any) => [number, number];
    readonly normalize_document_snapshot: (a: any, b: any) => any;
    readonly office_wasm_bridge_capabilities: () => [number, number, number];
    readonly office_wasm_yield: () => any;
    readonly parse_document: (a: any, b: number, c: number, d: any) => any;
    readonly parse_excel: (a: any, b: number, c: number, d: any) => any;
    readonly parse_office: (a: any, b: number, c: number, d: any) => any;
    readonly parser_protocol_version: () => number;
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
