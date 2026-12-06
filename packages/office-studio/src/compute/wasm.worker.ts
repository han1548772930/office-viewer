import { ComputeError, normalizeComputeError } from './errors.ts'
import { isRecord } from './protocol.ts'
import { assertWasmProtocol, requireWasmMemory } from '../platform/wasm/task-protocol.ts'
import type { WasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { ChartStatisticsParams } from './chart-protocol.ts'
import type { SlicerMembersParams } from './slicer-member-protocol.ts'
import type { CheckboxCellsParams } from './checkbox-cell-protocol.ts'
import type { ValidationListQueryParams } from './validation-list-query-protocol.ts'
import type { FormulaNumericParams } from './formula-numeric-protocol.ts'
import type { DocumentBidiParams } from './document-bidi-protocol.ts'
import type { DocumentShapingParams } from './document-shaping-protocol.ts'
import type { SheetRangeCursorParams } from './sheet-range-protocol.ts'
import type { PivotAggregateParams } from './pivot-protocol.ts'
import type { DrawingMLEffectParams } from './drawingml-effect-protocol'
import type { SparklineSamplesParams } from './sparkline-samples-protocol'
import type { TextToColumnsParams } from './text-to-columns-protocol.ts'
import type { RemoveDuplicatesParams } from './remove-duplicates-protocol.ts'
import type { MailMergeQueryParams } from './mail-merge-query-protocol.ts'
export interface WasmGoalSeekOwner { state(): unknown; observe(value: number): unknown; stop(): unknown; metadata(): unknown; free(): void }
export interface WasmLinearProgramOwner { state(): unknown; step(operations: number): unknown; copy_solution(): Float64Array; metadata(): unknown; free(): void }
export interface WasmTextToColumnsResult {
  copy_text(): Uint32Array; copy_fields(): Uint32Array; copy_rows(): Uint32Array; metadata(): unknown; free(): void
}

export interface WasmAggregate {
  step(budget: number): boolean
  progress(): number
  result(): unknown
  free(): void
}
export interface WasmIndexResult { copy_indices(): Uint32Array; metadata(): unknown; free(): void }
export interface WasmChartResult { copy_values(): Float64Array; copy_indices(): Uint32Array; metadata(): unknown; free(): void }
export interface WasmSlicerMemberResult { copy_indices(): Uint32Array; copy_has_data(): Uint8Array; metadata(): unknown; free(): void }
export interface WasmCheckboxCellsResult { copy_runs(): Uint32Array; metadata(): unknown; free(): void }
export interface WasmFormulaNumericResult { copy_values(): Float64Array; metadata(): unknown; free(): void }
export interface WasmDrawingMLEffectResult { copy_pixels(): Uint8Array; metadata(): unknown; free(): void }
export interface WasmSparklineSamplesResult {
  copy_values(): Float64Array; copy_x(): Float64Array; copy_indices(): Uint32Array
  copy_flags(): Uint8Array; copy_offsets(): Uint32Array; metadata(): unknown; free(): void
}
export interface WasmSheetRangeCursor { next_batch(cells: number): Uint32Array; metadata(): unknown; free(): void }
export interface WasmSheetCellMetadataProjection { copy_bytes(): Uint8Array; metadata(): unknown; free(): void }
export interface WasmPivotAggregateBatch { copy_values(): Float64Array; copy_states(): Uint8Array; metadata(): unknown; free(): void }
export interface WasmPivotAggregateTable {
  set_selection(selection: Uint8Array): void
  aggregate_batch(columns: Uint32Array, operations: Uint8Array, jobOffsets: Uint32Array, dimensions: Uint32Array,
    itemOffsets: Uint32Array, items: Uint32Array): WasmPivotAggregateBatch
  metadata(): unknown; free(): void
}
export interface WasmDocumentBidiResult {
  copy_levels(): Uint8Array; copy_base_levels(): Uint8Array; copy_paragraph_levels(): Uint8Array; metadata(): unknown; free(): void
}
export interface WasmDocumentShapingResult {
  copy_glyphs(): Uint32Array; copy_positions(): Float64Array; copy_path_offsets(): Uint32Array
  copy_path_commands(): Uint8Array; copy_path_coordinates(): Float64Array; metadata(): unknown; free(): void
}
export interface WasmOfficePasswordResult { copy_hash(): Uint8Array; metadata(): unknown; free(): void }
export interface WasmStepper<Result = WasmIndexResult> { step(budget: number): boolean; progress(): number; finish(): Result; free(): void }
export interface ComputeWasmModule {
  default(): Promise<unknown>
  compute_protocol_version(): number
  compute_version(): string
  compute_yield(): Promise<void>
  create_linear_program(input: Float64Array, control: { context: WasmTaskControl; params: {
    variables: number; constraints: number; nonNegative: boolean; maximize: boolean; precision: number; automaticScaling: boolean
  } }): WasmLinearProgramOwner
  create_goal_seek(control: { context: WasmTaskControl; params: { initialValue: number; targetValue: number; tolerance: number; maxIterations: number } }): WasmGoalSeekOwner
  create_remove_duplicates(keys: Uint32Array, control: { context: WasmTaskControl; params: RemoveDuplicatesParams }): WasmStepper
  create_office_password(input: Uint8Array, control: { context: WasmTaskControl; params: import('./office-password-protocol.ts').OfficePasswordParams }): WasmStepper<WasmOfficePasswordResult>
  create_text_to_columns(text: Uint32Array, offsets: Uint32Array,
    control: { context: WasmTaskControl; params: TextToColumnsParams }): WasmStepper<WasmTextToColumnsResult>
  create_sparkline_samples(values: Float64Array, states: Uint8Array, dates: Float64Array, offsets: Uint32Array,
    control: { context: WasmTaskControl; params: SparklineSamplesParams }): WasmStepper<WasmSparklineSamplesResult>
  create_drawingml_effects(layers: Uint8Array, control: { context: WasmTaskControl; params: DrawingMLEffectParams }): WasmStepper<WasmDrawingMLEffectResult>
  create_pivot_aggregate_table(values: Float64Array, states: Uint8Array, labels: Uint32Array,
    control: { context: WasmTaskControl; params: PivotAggregateParams }): WasmPivotAggregateTable
  create_sheet_range_cursor(rows: Uint32Array, columns: Uint32Array,
    control: { context: WasmTaskControl; params: SheetRangeCursorParams }): WasmSheetRangeCursor
  project_sheet_cell_metadata(bytes: Uint8Array,
    control: { context: WasmTaskControl; bindingCount: number; inputBytes: number }): WasmSheetCellMetadataProjection
  create_document_grammar(language: string): unknown
  create_document_bidi(text: Uint16Array, paragraphs: Uint32Array, directions: Uint8Array,
    control: { context: WasmTaskControl; params: DocumentBidiParams }): WasmStepper<WasmDocumentBidiResult>
  create_document_shaping(text: Uint16Array, segments: Uint32Array, fontBytes: Uint8Array,
    control: { context: WasmTaskControl; params: DocumentShapingParams }): WasmStepper<WasmDocumentShapingResult>
  create_formula_numeric(left: Float64Array, right: Float64Array,
    control: { context: WasmTaskControl; params: FormulaNumericParams }): WasmStepper<WasmFormulaNumericResult>
  create_validation_list_query(offsets: Uint32Array, textBytes: Uint8Array, queryBytes: Uint8Array,
    control: { context: WasmTaskControl; params: ValidationListQueryParams }): WasmStepper
  create_mail_merge_query(numbers: Float64Array, states: Uint8Array, textIds: Uint32Array,
    offsets: Uint32Array, characters: Uint32Array, ranks: Uint32Array,
    control: { context: WasmTaskControl; params: MailMergeQueryParams }): WasmStepper
  create_checkbox_cells(ranges: Uint32Array, merges: Uint32Array, positions: Uint32Array, actions: Uint8Array,
    control: { context: WasmTaskControl; params: CheckboxCellsParams }): WasmStepper<WasmCheckboxCellsResult>
  create_numeric_aggregate(values: Float64Array, states: Uint8Array, context: WasmTaskControl): WasmAggregate
  create_numeric_sort(values: Float64Array, states: Uint8Array, control: {
    context: WasmTaskControl; rowCount: number; directions: number[]; nullsLast: boolean
  }): WasmStepper
  create_numeric_filter(values: Float64Array, states: Uint8Array, control: {
    context: WasmTaskControl; rowCount: number; operators: number[]; lower: number[]; upper: number[]; matchAll: boolean
  }): WasmStepper
  create_chart_statistics(values: Float64Array, states: Uint8Array, categoryIds: Uint32Array,
    control: { context: WasmTaskControl; params: ChartStatisticsParams }): WasmStepper<WasmChartResult>
  create_slicer_members(values: Float64Array, states: Uint8Array, textIds: Uint32Array, availability: Uint8Array,
    textOffsets: Uint32Array, textBytes: Uint8Array, textRanks: Uint32Array,
    control: { context: WasmTaskControl; params: SlicerMembersParams }): WasmStepper<WasmSlicerMemberResult>
}
export interface LoadedComputeWasm { module: ComputeWasmModule; memory: WebAssembly.Memory }
export function isComputeWasmModule(value: unknown): value is ComputeWasmModule {
  return isRecord(value) && ['default', 'compute_protocol_version', 'compute_version', 'compute_yield',
    'create_office_password', 'create_linear_program', 'create_goal_seek', 'create_numeric_aggregate', 'create_numeric_sort', 'create_numeric_filter', 'create_chart_statistics', 'create_text_to_columns', 'create_remove_duplicates',
    'create_slicer_members', 'create_sparkline_samples', 'create_checkbox_cells', 'create_validation_list_query', 'create_mail_merge_query', 'create_formula_numeric',
    'create_document_grammar', 'create_document_bidi', 'create_document_shaping', 'create_sheet_range_cursor', 'project_sheet_cell_metadata', 'create_pivot_aggregate_table', 'create_drawingml_effects'].every((key) => typeof value[key] === 'function')
}
export async function initializeComputeWasm(value: unknown): Promise<LoadedComputeWasm> {
  if (!isComputeWasmModule(value)) throw new ComputeError('COMPUTE_WASM_API_MISSING', 'Rust 计算模块缺少协议 2 接口，请执行 build:compute')
  try {
    const memory = requireWasmMemory(await value.default())
    assertWasmProtocol(value.compute_protocol_version(), '计算模块')
    return { module: value, memory }
  } catch (error) { throw normalizeComputeError(error, 'COMPUTE_WASM_LOAD_FAILED') }
}
export async function loadComputeWasm(moduleUrl: string): Promise<LoadedComputeWasm> {
  let module: unknown
  try { module = await import(/* @vite-ignore */ moduleUrl) }
  catch (error) { throw new ComputeError('COMPUTE_WASM_LOAD_FAILED', 'Rust 计算模块加载失败，请先执行 build:compute', String(error)) }
  return initializeComputeWasm(module)
}
