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

export function clear_native_pdf_source(): void;

/**
 * Materialize the current authoring plan and copy one complete native page.
 * Both copy and assembly permissions are checked before cloning its graph.
 */
export function copy_native_pdf(control: any, source: Uint8Array | null | undefined, plan: any, index: number, images: Uint8Array | null | undefined, manifest: any, password?: Uint8Array | null): Promise<any>;

export function download_native_pdf(control: any, source: Uint8Array | null | undefined, plan: any, output: any, images: Uint8Array | null | undefined, manifest: any, password?: Uint8Array | null): Promise<any>;

export function inspect_native_pdf(control: any, source: Uint8Array, password?: Uint8Array | null): Promise<any>;

export function inspect_native_pdf_image(control: any, source: Uint8Array, format: any): Promise<any>;

export function inspect_native_pdf_signature_paths(control: any, source: Uint8Array, password?: Uint8Array | null, supplemental?: Uint8Array | null): Promise<any>;

export function inspect_native_pdf_signatures(control: any, source: Uint8Array, password?: Uint8Array | null): Promise<any>;

export function layout_native_pdf_content(control: any, input: any): Promise<any>;

export function merge_native_pdf(control: any, source: Uint8Array | null | undefined, plan: any, additions: Array<any>, index: number, images: Uint8Array | null | undefined, manifest: any, password?: Uint8Array | null): Promise<any>;

export function office_wasm_bridge_capabilities(): any;

/**
 * JavaScript entry point for the scoped browser/Worker macro-task scheduler.
 */
export function office_wasm_yield(): Promise<void>;

export function read_native_pdf_object_image(control: any, source: Uint8Array, request: any, password?: Uint8Array | null): Promise<any>;

export function read_native_pdf_text(control: any, source: Uint8Array | null | undefined, page: any, images: Uint8Array | null | undefined, manifest: any, password?: Uint8Array | null): Promise<any>;

/**
 * Read one unchanged page's text from the same parser used for its raster.
 */
export function read_retained_native_pdf_text(control: any, source: Uint8Array | null | undefined, page: any, key: string, byte_length: number): Promise<any>;

/**
 * Workers have no system font directories. Register the writer's bundled
 * faces before pdf_oxide caches its first font database for this instance.
 */
export function register_render_fonts(): void;

export function render_native_pdf_page(control: any, source: Uint8Array | null | undefined, input: any, images: Uint8Array | null | undefined, manifest: any, password?: Uint8Array | null): Promise<any>;

/**
 * Render successive unmodified pages from one owned parser in this Worker.
 * A warm call borrows the parser only during synchronous rendering.
 */
export function render_retained_native_pdf_page(control: any, source: Uint8Array | null | undefined, input: any, key: string, byte_length: number): Promise<any>;

export function search_native_pdf(control: any, source: Uint8Array | null | undefined, input: any, images: Uint8Array | null | undefined, manifest: any, password?: Uint8Array | null): Promise<any>;

export function transform_native_pdf(control: any, source: Uint8Array | null | undefined, plan: any, operation: any, images: Uint8Array | null | undefined, manifest: any, password?: Uint8Array | null, opening_credential?: Uint8Array | null, owner_credential?: Uint8Array | null): Promise<any>;

/**
 * Validate native font encoding and the expected replacement count without
 * returning a complete temporary PDF across the Worker boundary.
 */
export function validate_native_pdf_text_edits(control: any, source: Uint8Array | null | undefined, pages: any, password?: Uint8Array | null): Promise<any>;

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

export function write_native_pdf(control: any, source: Uint8Array | null | undefined, plan: any, images: Uint8Array | null | undefined, manifest: any, password?: Uint8Array | null, extraction?: boolean | null): Promise<any>;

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
    readonly clear_native_pdf_source: () => void;
    readonly copy_native_pdf: (a: any, b: number, c: any, d: number, e: number, f: any, g: number) => any;
    readonly download_native_pdf: (a: any, b: number, c: any, d: any, e: number, f: any, g: number) => any;
    readonly editorinputhost_dispose: (a: number) => [number, number];
    readonly editorinputhost_focus_and_select: (a: number, b: any) => [number, number, number];
    readonly editorinputhost_new: (a: any, b: any) => [number, number, number];
    readonly editorinputhost_status: (a: number) => [number, number, number];
    readonly editorinputhost_update_context: (a: number, b: any) => [number, number];
    readonly inspect_native_pdf: (a: any, b: any, c: number) => any;
    readonly inspect_native_pdf_image: (a: any, b: any, c: any) => any;
    readonly inspect_native_pdf_signature_paths: (a: any, b: any, c: number, d: number) => any;
    readonly inspect_native_pdf_signatures: (a: any, b: any, c: number) => any;
    readonly layout_native_pdf_content: (a: any, b: any) => any;
    readonly merge_native_pdf: (a: any, b: number, c: any, d: any, e: number, f: number, g: any, h: number) => any;
    readonly office_wasm_bridge_capabilities: () => [number, number, number];
    readonly office_wasm_yield: () => any;
    readonly read_native_pdf_object_image: (a: any, b: any, c: any, d: number) => any;
    readonly read_native_pdf_text: (a: any, b: number, c: any, d: number, e: any, f: number) => any;
    readonly read_retained_native_pdf_text: (a: any, b: number, c: any, d: number, e: number, f: number) => any;
    readonly register_render_fonts: () => void;
    readonly render_native_pdf_page: (a: any, b: number, c: any, d: number, e: any, f: number) => any;
    readonly render_retained_native_pdf_page: (a: any, b: number, c: any, d: number, e: number, f: number) => any;
    readonly search_native_pdf: (a: any, b: number, c: any, d: number, e: any, f: number) => any;
    readonly transform_native_pdf: (a: any, b: number, c: any, d: any, e: number, f: any, g: number, h: number, i: number) => any;
    readonly validate_native_pdf_text_edits: (a: any, b: number, c: any, d: number) => any;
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
    readonly write_native_pdf: (a: any, b: number, c: any, d: number, e: any, f: number, g: number) => any;
    readonly qcms_profile_precache_output_transform: (a: number) => void;
    readonly lut_inverse_interp16: (a: number, b: number, c: number) => number;
    readonly qcms_transform_data_rgb_out_lut: (a: number, b: number, c: number, d: number) => void;
    readonly qcms_transform_data_rgba_out_lut: (a: number, b: number, c: number, d: number) => void;
    readonly qcms_transform_data_bgra_out_lut: (a: number, b: number, c: number, d: number) => void;
    readonly qcms_transform_data_rgb_out_lut_precache: (a: number, b: number, c: number, d: number) => void;
    readonly qcms_transform_data_rgba_out_lut_precache: (a: number, b: number, c: number, d: number) => void;
    readonly qcms_transform_data_bgra_out_lut_precache: (a: number, b: number, c: number, d: number) => void;
    readonly lut_interp_linear16: (a: number, b: number, c: number) => number;
    readonly qcms_enable_iccv4: () => void;
    readonly qcms_profile_is_bogus: (a: number) => number;
    readonly qcms_transform_release: (a: number) => void;
    readonly qcms_white_point_sRGB: (a: number) => void;
    readonly wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___js_sys_b86527dfd3d4f8f___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined___js_sys_b86527dfd3d4f8f___Function_fn_wasm_bindgen_b1843d16e3a03dbd___JsValue_____wasm_bindgen_b1843d16e3a03dbd___sys__Undefined_______true_: (a: number, b: number, c: any, d: any) => void;
    readonly wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___wasm_bindgen_b1843d16e3a03dbd___JsValue__core_6a51abefd5362b2___result__Result_____wasm_bindgen_b1843d16e3a03dbd___JsError___true_: (a: number, b: number, c: any) => [number, number];
    readonly wasm_bindgen_b1843d16e3a03dbd___convert__closures_____invoke___web_sys_ea9390e72e40daed___features__gen_Event__Event______true_: (a: number, b: number, c: any) => void;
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
