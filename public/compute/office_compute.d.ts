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

export class DocumentBidiOwnedResult {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_base_levels(): Uint8Array;
    copy_levels(): Uint8Array;
    copy_paragraph_levels(): Uint8Array;
    metadata(): any;
}

export class DocumentBidiStepper {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    finish(): DocumentBidiOwnedResult;
    progress(): number;
    step(budget: number): boolean;
}

/**
 * Owns a curated rule group; release on language eviction, cancellation or Worker disposal.
 */
export class DocumentGrammarOwner {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Analyze one bounded text unit. The main thread terminates the Worker on cancellation.
     */
    check(text: Uint16Array, control: any): any;
    /**
     * DTO conversions are reported separately from binary copies. There is no zero-copy output.
     */
    transfer_stats(): any;
}

export class DocumentShapingOwnedResult {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_glyphs(): Uint32Array;
    copy_path_commands(): Uint8Array;
    copy_path_coordinates(): Float64Array;
    copy_path_offsets(): Uint32Array;
    copy_positions(): Float64Array;
    metadata(): any;
}

export class DocumentShapingStepper {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    finish(): DocumentShapingOwnedResult;
    progress(): number;
    step(budget: number): boolean;
}

/**
 * Owns a compiled dictionary; free it when its worker evicts the language.
 */
export class DocumentSpellingDictionary {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Check packed UTF-8 words. The offsets start at zero and end at the buffer length.
     * Each result is 0 (misspelled) or 1 (valid), in input order.
     */
    check_batch(text: Uint8Array, offsets: Uint32Array): Uint8Array;
    /**
     * Compute suggestions only for the word being reviewed, retaining dictionary order.
     */
    suggest(word: Uint8Array): any;
    /**
     * Actual copies between JavaScript and WASM, cumulative for this dictionary owner.
     */
    transfer_stats(): any;
}

export class DrawingMLEffectResult {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_pixels(): Uint8Array;
    metadata(): any;
}

export class DrawingMLEffectStepper {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    finish(): DrawingMLEffectResult;
    progress(): number;
    step(scanlines: number): boolean;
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

export class FormulaNumericOwnedResult {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_values(): Float64Array;
    metadata(): any;
}

export class FormulaNumericStepper {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    finish(): FormulaNumericOwnedResult;
    progress(): number;
    step(budget: number): boolean;
}

/**
 * Owned bounded search state; JS must free it when finished or cancelled.
 */
export class GoalSeekOwner {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Return the matching context and actual typed control conversions.
     */
    metadata(): any;
    /**
     * Advance with one scalar result; no workbook crosses the Rust boundary.
     */
    observe(value: number): any;
    /**
     * Read a structured state, accounting for the DTO conversion.
     */
    state(): any;
    /**
     * Retain the last valid trial and mark an unfinished search stopped.
     */
    stop(): any;
}

/**
 * Single retained tableau. Call `free` on completion, cancellation or failure.
 */
export class LinearProgramOwner {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Independent output survives owner release and linear-memory growth.
     * A failed copy leaves the tableau available for retry.
     */
    copy_solution(): Float64Array;
    /**
     * Actual boundary copies and typed control conversions.
     */
    metadata(): any;
    /**
     * Inspect progress without copying the variable vector.
     */
    state(): any;
    /**
     * Advance bounded work, allowing the Worker to yield between calls.
     */
    step(operations: number): any;
}

export class NumericAggregator {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    progress(): number;
    result(): any;
    step(budget: number): boolean;
}

export class NumericChartResult {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_indices(): Uint32Array;
    copy_values(): Float64Array;
    metadata(): any;
}

export class NumericChartStatistics {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    finish(): NumericChartResult;
    progress(): number;
    step(jobs: number): boolean;
}

export class NumericIndexFilter {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    finish(): NumericIndexResult;
    progress(): number;
    step(budget: number): boolean;
}

export class NumericIndexResult {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * No result Vec clone or glue copy. Only the effective index region is
     * copied once into a JS-owned buffer; callers may transfer that buffer.
     */
    copy_indices(): Uint32Array;
    metadata(): any;
}

export class NumericIndexSort {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    finish(): NumericIndexResult;
    progress(): number;
    step(budget: number): boolean;
}

export class OfficePasswordOwner {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    finish(): OfficePasswordResult;
    progress(): number;
    step(budget: number): boolean;
}

export class OfficePasswordResult {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_hash(): Uint8Array;
    metadata(): any;
}

export class RemoveDuplicatesOwnedResult {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_indices(): Uint32Array;
    metadata(): any;
}

export class RemoveDuplicatesStepper {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    finish(): RemoveDuplicatesOwnedResult;
    progress(): number;
    step(budget: number): boolean;
}

/**
 * Independent output bytes; neither an input lease nor WASM linear memory is exposed.
 */
export class SheetCellMetadataProjection {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_bytes(): Uint8Array;
    metadata(): any;
}

export class SparklineSamplesOwnedResult {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_flags(): Uint8Array;
    copy_indices(): Uint32Array;
    copy_offsets(): Uint32Array;
    copy_values(): Float64Array;
    copy_x(): Float64Array;
    metadata(): any;
}

export class SparklineSamplesStepper {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    finish(): SparklineSamplesOwnedResult;
    progress(): number;
    step(budget: number): boolean;
}

export class TextToColumnsOwnedResult {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_fields(): Uint32Array;
    copy_rows(): Uint32Array;
    copy_text(): Uint32Array;
    metadata(): any;
}

export class TextToColumnsStepper {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    finish(): TextToColumnsOwnedResult;
    progress(): number;
    step(budget: number): boolean;
}

export class TypedCheckboxCells {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    finish(): TypedCheckboxCellsResult;
    progress(): number;
    step(budget: number): boolean;
}

export class TypedCheckboxCellsResult {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_runs(): Uint32Array;
    metadata(): any;
}

/**
 * Unique owner of a budgeted query; free releases all retained input buffers.
 */
export class TypedMailMergeQuery {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Moves the result and drops dictionaries, plan, and sorting scratch space.
     */
    finish(): TypedMailMergeQueryResult;
    /**
     * Returns measured row/merge work, with no timer-derived progress.
     */
    progress(): number;
    /**
     * A failed step destroys the retained input owner immediately.
     */
    step(budget: number): boolean;
}

/**
 * Completed query rows; the default JS output is an independent buffer.
 */
export class TypedMailMergeQueryResult {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * The bridge leases only after allocating the JS destination, refreshes the
     * view against current memory, and copies once without await or reentrancy.
     */
    copy_indices(): Uint32Array;
    /**
     * Read after copy_indices to include its measured outbound copy.
     */
    metadata(): any;
}

export class TypedPivotAggregateBatch {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_states(): Uint8Array;
    copy_values(): Float64Array;
    metadata(): any;
}

export class TypedPivotAggregateTable {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    aggregate_batch(columns: Uint32Array, operations: Uint8Array, job_offsets: Uint32Array, dimensions: Uint32Array, item_offsets: Uint32Array, items: Uint32Array): TypedPivotAggregateBatch;
    metadata(): any;
    set_selection(selection: Uint8Array): void;
}

export class TypedSheetRangeCursor {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    metadata(): any;
    next_batch(cells: number): Uint32Array;
}

export class TypedSlicerMemberResult {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    copy_has_data(): Uint8Array;
    /**
     * Shared bridge acquires a synchronous immutable lease only after the
     * JS destination allocation. Views never escape/await/reenter; each call
     * rebuilds its view against current memory, including after memory.grow.
     */
    copy_indices(): Uint32Array;
    metadata(): any;
}

export class TypedSlicerMembers {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    finish(): TypedSlicerMemberResult;
    progress(): number;
    step(budget: number): boolean;
}

export class TypedValidationListQuery {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    finish(): TypedValidationListQueryResult;
    progress(): number;
    step(budget: number): boolean;
}

export class TypedValidationListQueryResult {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * The shared bridge creates a synchronous lease after destination
     * allocation and copies only the requested indices. No view escapes,
     * crosses await or survives memory.grow/reentrancy; the JS buffer is independent.
     */
    copy_indices(): Uint32Array;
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

export function compute_protocol_version(): number;

export function compute_version(): string;

export function compute_yield(): Promise<void>;

export function create_chart_statistics(values: Float64Array, states: Uint8Array, category_ids: Uint32Array, control: any): NumericChartStatistics;

export function create_checkbox_cells(ranges: Uint32Array, merges: Uint32Array, positions: Uint32Array, actions: Uint8Array, control: any): TypedCheckboxCells;

export function create_document_bidi(text: Uint16Array, paragraphs: Uint32Array, directions: Uint8Array, control: any): DocumentBidiStepper;

/**
 * The host yields before constructing or invoking this synchronous upstream engine.
 */
export function create_document_grammar(language: string): DocumentGrammarOwner;

export function create_document_shaping(text: Uint16Array, segments: Uint32Array, font_bytes: Uint8Array, control: any): DocumentShapingStepper;

export function create_document_shaping_batch(text: Uint16Array, segments: Uint32Array, font_bytes: Uint8Array, control: any): DocumentShapingStepper;

/**
 * Load original UTF-8 dictionary files using one copy per buffer into WASM.
 */
export function create_document_spelling_dictionary(aff: Uint8Array, dic: Uint8Array): DocumentSpellingDictionary;

export function create_drawingml_effects(layers: Uint8Array, control: any): DrawingMLEffectStepper;

export function create_formula_numeric(left: Float64Array, right: Float64Array, control: any): FormulaNumericStepper;

/**
 * Construct a search from a typed control DTO under the shared task budget.
 */
export function create_goal_seek(control: any): GoalSeekOwner;

/**
 * Copy one row-major coefficient matrix after shape and peak-budget checks.
 */
export function create_linear_program(input: Float64Array, control: any): LinearProgramOwner;

/**
 * Check admission before copying six ordinary typed arrays into retained memory.
 */
export function create_mail_merge_query(numbers: Float64Array, states: Uint8Array, text_ids: Uint32Array, offsets: Uint32Array, characters: Uint32Array, ranks: Uint32Array, control: any): TypedMailMergeQuery;

export function create_numeric_aggregate(values: Float64Array, states: Uint8Array, control: any): NumericAggregator;

export function create_numeric_filter(values: Float64Array, states: Uint8Array, control: any): NumericIndexFilter;

export function create_numeric_sort(values: Float64Array, states: Uint8Array, control: any): NumericIndexSort;

export function create_office_password(input: Uint8Array, control: any): OfficePasswordOwner;

export function create_pivot_aggregate_table(values: Float64Array, states: Uint8Array, labels: Uint32Array, control: any): TypedPivotAggregateTable;

export function create_remove_duplicates(keys: Uint32Array, control: any): RemoveDuplicatesStepper;

export function create_sheet_range_cursor(rows: Uint32Array, columns: Uint32Array, control: any): TypedSheetRangeCursor;

export function create_slicer_members(values: Float64Array, states: Uint8Array, text_ids: Uint32Array, availability: Uint8Array, text_offsets: Uint32Array, text_bytes: Uint8Array, text_ranks: Uint32Array, control: any): TypedSlicerMembers;

export function create_sparkline_samples(values: Float64Array, states: Uint8Array, dates: Float64Array, offsets: Uint32Array, control: any): SparklineSamplesStepper;

/**
 * Copies two independent inputs into an owned, cancellable parsing plan.
 */
export function create_text_to_columns(text: Uint32Array, offsets: Uint32Array, control: any): TextToColumnsStepper;

export function create_validation_list_query(offsets: Uint32Array, text_bytes: Uint8Array, query_bytes: Uint8Array, control: any): TypedValidationListQuery;

export function office_wasm_bridge_capabilities(): any;

/**
 * JavaScript entry point for the scoped browser/Worker macro-task scheduler.
 */
export function office_wasm_yield(): Promise<void>;

export function project_sheet_cell_metadata(input: Uint8Array, control: any): SheetCellMetadataProjection;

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
    readonly __wbg_documentbidiownedresult_free: (a: number, b: number) => void;
    readonly __wbg_documentbidistepper_free: (a: number, b: number) => void;
    readonly __wbg_documentgrammarowner_free: (a: number, b: number) => void;
    readonly __wbg_documentshapingownedresult_free: (a: number, b: number) => void;
    readonly __wbg_documentshapingstepper_free: (a: number, b: number) => void;
    readonly __wbg_documentspellingdictionary_free: (a: number, b: number) => void;
    readonly __wbg_drawingmleffectresult_free: (a: number, b: number) => void;
    readonly __wbg_drawingmleffectstepper_free: (a: number, b: number) => void;
    readonly __wbg_editorinputhost_free: (a: number, b: number) => void;
    readonly __wbg_formulanumericownedresult_free: (a: number, b: number) => void;
    readonly __wbg_formulanumericstepper_free: (a: number, b: number) => void;
    readonly __wbg_goalseekowner_free: (a: number, b: number) => void;
    readonly __wbg_linearprogramowner_free: (a: number, b: number) => void;
    readonly __wbg_numericaggregator_free: (a: number, b: number) => void;
    readonly __wbg_numericchartresult_free: (a: number, b: number) => void;
    readonly __wbg_numericchartstatistics_free: (a: number, b: number) => void;
    readonly __wbg_numericindexfilter_free: (a: number, b: number) => void;
    readonly __wbg_numericindexresult_free: (a: number, b: number) => void;
    readonly __wbg_numericindexsort_free: (a: number, b: number) => void;
    readonly __wbg_officepasswordowner_free: (a: number, b: number) => void;
    readonly __wbg_officepasswordresult_free: (a: number, b: number) => void;
    readonly __wbg_removeduplicatesownedresult_free: (a: number, b: number) => void;
    readonly __wbg_removeduplicatesstepper_free: (a: number, b: number) => void;
    readonly __wbg_sheetcellmetadataprojection_free: (a: number, b: number) => void;
    readonly __wbg_sparklinesamplesownedresult_free: (a: number, b: number) => void;
    readonly __wbg_sparklinesamplesstepper_free: (a: number, b: number) => void;
    readonly __wbg_texttocolumnsownedresult_free: (a: number, b: number) => void;
    readonly __wbg_texttocolumnsstepper_free: (a: number, b: number) => void;
    readonly __wbg_typedcheckboxcells_free: (a: number, b: number) => void;
    readonly __wbg_typedcheckboxcellsresult_free: (a: number, b: number) => void;
    readonly __wbg_typedmailmergequery_free: (a: number, b: number) => void;
    readonly __wbg_typedmailmergequeryresult_free: (a: number, b: number) => void;
    readonly __wbg_typedpivotaggregatebatch_free: (a: number, b: number) => void;
    readonly __wbg_typedpivotaggregatetable_free: (a: number, b: number) => void;
    readonly __wbg_typedsheetrangecursor_free: (a: number, b: number) => void;
    readonly __wbg_typedslicermemberresult_free: (a: number, b: number) => void;
    readonly __wbg_typedslicermembers_free: (a: number, b: number) => void;
    readonly __wbg_typedvalidationlistquery_free: (a: number, b: number) => void;
    readonly __wbg_typedvalidationlistqueryresult_free: (a: number, b: number) => void;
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
    readonly compute_protocol_version: () => number;
    readonly compute_version: () => [number, number];
    readonly compute_yield: () => any;
    readonly create_chart_statistics: (a: any, b: any, c: any, d: any) => [number, number, number];
    readonly create_checkbox_cells: (a: any, b: any, c: any, d: any, e: any) => [number, number, number];
    readonly create_document_bidi: (a: any, b: any, c: any, d: any) => [number, number, number];
    readonly create_document_grammar: (a: number, b: number) => [number, number, number];
    readonly create_document_shaping: (a: any, b: any, c: any, d: any) => [number, number, number];
    readonly create_document_shaping_batch: (a: any, b: any, c: any, d: any) => [number, number, number];
    readonly create_document_spelling_dictionary: (a: any, b: any) => [number, number, number];
    readonly create_drawingml_effects: (a: any, b: any) => [number, number, number];
    readonly create_formula_numeric: (a: any, b: any, c: any) => [number, number, number];
    readonly create_goal_seek: (a: any) => [number, number, number];
    readonly create_linear_program: (a: any, b: any) => [number, number, number];
    readonly create_mail_merge_query: (a: any, b: any, c: any, d: any, e: any, f: any, g: any) => [number, number, number];
    readonly create_numeric_aggregate: (a: any, b: any, c: any) => [number, number, number];
    readonly create_numeric_filter: (a: any, b: any, c: any) => [number, number, number];
    readonly create_numeric_sort: (a: any, b: any, c: any) => [number, number, number];
    readonly create_office_password: (a: any, b: any) => [number, number, number];
    readonly create_pivot_aggregate_table: (a: any, b: any, c: any, d: any) => [number, number, number];
    readonly create_remove_duplicates: (a: any, b: any) => [number, number, number];
    readonly create_sheet_range_cursor: (a: any, b: any, c: any) => [number, number, number];
    readonly create_slicer_members: (a: any, b: any, c: any, d: any, e: any, f: any, g: any, h: any) => [number, number, number];
    readonly create_sparkline_samples: (a: any, b: any, c: any, d: any, e: any) => [number, number, number];
    readonly create_text_to_columns: (a: any, b: any, c: any) => [number, number, number];
    readonly create_validation_list_query: (a: any, b: any, c: any, d: any) => [number, number, number];
    readonly documentbidiownedresult_copy_base_levels: (a: number) => [number, number, number];
    readonly documentbidiownedresult_copy_levels: (a: number) => [number, number, number];
    readonly documentbidiownedresult_copy_paragraph_levels: (a: number) => [number, number, number];
    readonly documentbidiownedresult_metadata: (a: number) => [number, number, number];
    readonly documentbidistepper_finish: (a: number) => [number, number, number];
    readonly documentbidistepper_progress: (a: number) => [number, number, number];
    readonly documentbidistepper_step: (a: number, b: number) => [number, number, number];
    readonly documentgrammarowner_check: (a: number, b: any, c: any) => [number, number, number];
    readonly documentgrammarowner_transfer_stats: (a: number) => [number, number, number];
    readonly documentshapingownedresult_copy_glyphs: (a: number) => [number, number, number];
    readonly documentshapingownedresult_copy_path_commands: (a: number) => [number, number, number];
    readonly documentshapingownedresult_copy_path_coordinates: (a: number) => [number, number, number];
    readonly documentshapingownedresult_copy_path_offsets: (a: number) => [number, number, number];
    readonly documentshapingownedresult_copy_positions: (a: number) => [number, number, number];
    readonly documentshapingownedresult_metadata: (a: number) => [number, number, number];
    readonly documentshapingstepper_finish: (a: number) => [number, number, number];
    readonly documentshapingstepper_progress: (a: number) => [number, number, number];
    readonly documentshapingstepper_step: (a: number, b: number) => [number, number, number];
    readonly documentspellingdictionary_check_batch: (a: number, b: any, c: any) => [number, number, number];
    readonly documentspellingdictionary_suggest: (a: number, b: any) => [number, number, number];
    readonly documentspellingdictionary_transfer_stats: (a: number) => [number, number, number];
    readonly drawingmleffectresult_copy_pixels: (a: number) => [number, number, number];
    readonly drawingmleffectresult_metadata: (a: number) => [number, number, number];
    readonly drawingmleffectstepper_finish: (a: number) => [number, number, number];
    readonly drawingmleffectstepper_progress: (a: number) => [number, number, number];
    readonly drawingmleffectstepper_step: (a: number, b: number) => [number, number, number];
    readonly editorinputhost_dispose: (a: number) => [number, number];
    readonly editorinputhost_focus_and_select: (a: number, b: any) => [number, number, number];
    readonly editorinputhost_new: (a: any, b: any) => [number, number, number];
    readonly editorinputhost_status: (a: number) => [number, number, number];
    readonly editorinputhost_update_context: (a: number, b: any) => [number, number];
    readonly formulanumericownedresult_copy_values: (a: number) => [number, number, number];
    readonly formulanumericownedresult_metadata: (a: number) => [number, number, number];
    readonly formulanumericstepper_finish: (a: number) => [number, number, number];
    readonly formulanumericstepper_progress: (a: number) => [number, number, number];
    readonly formulanumericstepper_step: (a: number, b: number) => [number, number, number];
    readonly goalseekowner_metadata: (a: number) => [number, number, number];
    readonly goalseekowner_observe: (a: number, b: number) => [number, number, number];
    readonly goalseekowner_state: (a: number) => [number, number, number];
    readonly goalseekowner_stop: (a: number) => [number, number, number];
    readonly linearprogramowner_copy_solution: (a: number) => [number, number, number];
    readonly linearprogramowner_metadata: (a: number) => [number, number, number];
    readonly linearprogramowner_state: (a: number) => [number, number, number];
    readonly linearprogramowner_step: (a: number, b: number) => [number, number, number];
    readonly numericaggregator_progress: (a: number) => number;
    readonly numericaggregator_result: (a: number) => [number, number, number];
    readonly numericaggregator_step: (a: number, b: number) => [number, number, number];
    readonly numericchartresult_copy_indices: (a: number) => [number, number, number];
    readonly numericchartresult_copy_values: (a: number) => [number, number, number];
    readonly numericchartresult_metadata: (a: number) => [number, number, number];
    readonly numericchartstatistics_finish: (a: number) => [number, number, number];
    readonly numericchartstatistics_progress: (a: number) => [number, number, number];
    readonly numericchartstatistics_step: (a: number, b: number) => [number, number, number];
    readonly numericindexfilter_finish: (a: number) => [number, number, number];
    readonly numericindexfilter_progress: (a: number) => [number, number, number];
    readonly numericindexfilter_step: (a: number, b: number) => [number, number, number];
    readonly numericindexresult_copy_indices: (a: number) => [number, number, number];
    readonly numericindexresult_metadata: (a: number) => [number, number, number];
    readonly numericindexsort_finish: (a: number) => [number, number, number];
    readonly numericindexsort_progress: (a: number) => [number, number, number];
    readonly numericindexsort_step: (a: number, b: number) => [number, number, number];
    readonly office_wasm_bridge_capabilities: () => [number, number, number];
    readonly office_wasm_yield: () => any;
    readonly officepasswordowner_finish: (a: number) => [number, number, number];
    readonly officepasswordowner_progress: (a: number) => number;
    readonly officepasswordowner_step: (a: number, b: number) => [number, number, number];
    readonly officepasswordresult_copy_hash: (a: number) => [number, number, number];
    readonly officepasswordresult_metadata: (a: number) => [number, number, number];
    readonly project_sheet_cell_metadata: (a: any, b: any) => [number, number, number];
    readonly removeduplicatesownedresult_copy_indices: (a: number) => [number, number, number];
    readonly removeduplicatesownedresult_metadata: (a: number) => [number, number, number];
    readonly removeduplicatesstepper_finish: (a: number) => [number, number, number];
    readonly removeduplicatesstepper_progress: (a: number) => [number, number, number];
    readonly removeduplicatesstepper_step: (a: number, b: number) => [number, number, number];
    readonly sheetcellmetadataprojection_copy_bytes: (a: number) => [number, number, number];
    readonly sheetcellmetadataprojection_metadata: (a: number) => [number, number, number];
    readonly sparklinesamplesownedresult_copy_flags: (a: number) => [number, number, number];
    readonly sparklinesamplesownedresult_copy_indices: (a: number) => [number, number, number];
    readonly sparklinesamplesownedresult_copy_offsets: (a: number) => [number, number, number];
    readonly sparklinesamplesownedresult_copy_values: (a: number) => [number, number, number];
    readonly sparklinesamplesownedresult_copy_x: (a: number) => [number, number, number];
    readonly sparklinesamplesownedresult_metadata: (a: number) => [number, number, number];
    readonly sparklinesamplesstepper_finish: (a: number) => [number, number, number];
    readonly sparklinesamplesstepper_progress: (a: number) => [number, number, number];
    readonly sparklinesamplesstepper_step: (a: number, b: number) => [number, number, number];
    readonly texttocolumnsownedresult_copy_fields: (a: number) => [number, number, number];
    readonly texttocolumnsownedresult_copy_rows: (a: number) => [number, number, number];
    readonly texttocolumnsownedresult_copy_text: (a: number) => [number, number, number];
    readonly texttocolumnsownedresult_metadata: (a: number) => [number, number, number];
    readonly texttocolumnsstepper_finish: (a: number) => [number, number, number];
    readonly texttocolumnsstepper_progress: (a: number) => [number, number, number];
    readonly texttocolumnsstepper_step: (a: number, b: number) => [number, number, number];
    readonly typedcheckboxcells_finish: (a: number) => [number, number, number];
    readonly typedcheckboxcells_progress: (a: number) => [number, number, number];
    readonly typedcheckboxcells_step: (a: number, b: number) => [number, number, number];
    readonly typedcheckboxcellsresult_copy_runs: (a: number) => [number, number, number];
    readonly typedcheckboxcellsresult_metadata: (a: number) => [number, number, number];
    readonly typedmailmergequery_finish: (a: number) => [number, number, number];
    readonly typedmailmergequery_progress: (a: number) => [number, number, number];
    readonly typedmailmergequery_step: (a: number, b: number) => [number, number, number];
    readonly typedmailmergequeryresult_copy_indices: (a: number) => [number, number, number];
    readonly typedmailmergequeryresult_metadata: (a: number) => [number, number, number];
    readonly typedpivotaggregatebatch_copy_states: (a: number) => [number, number, number];
    readonly typedpivotaggregatebatch_copy_values: (a: number) => [number, number, number];
    readonly typedpivotaggregatebatch_metadata: (a: number) => [number, number, number];
    readonly typedpivotaggregatetable_aggregate_batch: (a: number, b: any, c: any, d: any, e: any, f: any, g: any) => [number, number, number];
    readonly typedpivotaggregatetable_metadata: (a: number) => [number, number, number];
    readonly typedpivotaggregatetable_set_selection: (a: number, b: any) => [number, number];
    readonly typedsheetrangecursor_metadata: (a: number) => [number, number, number];
    readonly typedsheetrangecursor_next_batch: (a: number, b: number) => [number, number, number];
    readonly typedslicermemberresult_copy_has_data: (a: number) => [number, number, number];
    readonly typedslicermemberresult_copy_indices: (a: number) => [number, number, number];
    readonly typedslicermemberresult_metadata: (a: number) => [number, number, number];
    readonly typedslicermembers_finish: (a: number) => [number, number, number];
    readonly typedslicermembers_progress: (a: number) => [number, number, number];
    readonly typedslicermembers_step: (a: number, b: number) => [number, number, number];
    readonly typedvalidationlistquery_finish: (a: number) => [number, number, number];
    readonly typedvalidationlistquery_progress: (a: number) => [number, number, number];
    readonly typedvalidationlistquery_step: (a: number, b: number) => [number, number, number];
    readonly typedvalidationlistqueryresult_copy_indices: (a: number) => [number, number, number];
    readonly typedvalidationlistqueryresult_metadata: (a: number) => [number, number, number];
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
    readonly wasm_bindgen_b256543fee00b9ef___convert__closures_____invoke___js_sys_169fef995712a120___Function_fn_wasm_bindgen_b256543fee00b9ef___JsValue_____wasm_bindgen_b256543fee00b9ef___sys__Undefined___js_sys_169fef995712a120___Function_fn_wasm_bindgen_b256543fee00b9ef___JsValue_____wasm_bindgen_b256543fee00b9ef___sys__Undefined_______true_: (a: number, b: number, c: any, d: any) => void;
    readonly wasm_bindgen_b256543fee00b9ef___convert__closures_____invoke___wasm_bindgen_b256543fee00b9ef___JsValue__core_6a51abefd5362b2___result__Result_____wasm_bindgen_b256543fee00b9ef___JsError___true_: (a: number, b: number, c: any) => [number, number];
    readonly wasm_bindgen_b256543fee00b9ef___convert__closures_____invoke___web_sys_6e1261ce142dc298___features__gen_Event__Event______true_: (a: number, b: number, c: any) => void;
    readonly wasm_bindgen_b256543fee00b9ef___convert__closures_____invoke_______true_: (a: number, b: number) => void;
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
