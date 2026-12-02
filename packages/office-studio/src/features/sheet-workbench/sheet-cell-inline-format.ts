import type { FontStyle } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import type { ExcelCellView } from '../../services/excelViewAdapter.ts'
import { isSheetTextNumberFormat } from './sheet-number-format.ts'
import { sheetCellRichTextMatches, spliceSheetCellRichText } from './sheet-cell-rich-text-edit.ts'
import { setSheetCellRichTextFont, sheetCellFontValues, type SheetRichTextFontField, type SheetRichTextFontValue } from './sheet-cell-rich-text-style.ts'
import { applySheetCellTextEdit, isSheetCellTextBoundary, projectSheetCellInputEditTrace, sameSheetCellTextEdit,
  type SheetCellInputEditRecorder, type SheetCellInputEditTrace, type SheetCellTextEditOperation } from './sheet-cell-input-trace.ts'
import { nextSheetFontFormatSize, type SheetFontFormatAction } from './sheet-font-format-command.ts'
import { SHEET_FONT_STYLE_FIELDS } from './sheet-style-inheritance.ts'

export interface SheetCellInlineFormatEdit {
  /** Number of text edits already applied when the font command ran. */
  at: number
  input: string
  start: number
  end: number
  field: SheetRichTextFontField
  value: SheetRichTextFontValue
}
export interface SheetCellInlineFormatReplay {
  cell: ExcelCellView
  typing?: { position: number; font: Partial<FontStyle> }
}
export interface SheetCellInlineReplayOptions {
  numberFormat: string
  overwrite?: boolean
  /** Host model revision, in addition to the stable source-cell snapshot. */
  sourceRevision?: number
}
interface InlineReplayState {
  editor: string
  raw: string
  runs: Record<string, unknown>[]
  typing?: SheetCellInlineFormatReplay['typing']
  emptyDonor?: Record<string, unknown>
  emptyDonorPosition?: number
  payloadBudget: number
}
const fontFields: readonly SheetRichTextFontField[] = SHEET_FONT_STYLE_FIELDS

export function readSheetCellInlineFormats(value: unknown, trace: SheetCellInputEditTrace): SheetCellInlineFormatEdit[] {
  if (!Array.isArray(value)) throw new TypeError('局部文字格式轨迹必须是数组。')
  const inputs = [trace.source]
  for (const operation of trace.operations) {
    const next = applySheetCellTextEdit(inputs.at(-1)!, operation)
    if (next === undefined) throw new TypeError('文字格式对应的输入轨迹无效。')
    inputs.push(next)
  }
  let previous = 0
  return value.map(item => {
    if (!item || typeof item !== 'object' || Array.isArray(item)) throw new TypeError('局部文字格式操作必须是对象。')
    const edit = item as Record<string, unknown>
    if (typeof edit.at !== 'number' || !Number.isSafeInteger(edit.at) || edit.at < previous || edit.at > trace.operations.length
      || typeof edit.input !== 'string' || edit.input !== inputs[edit.at]
      || typeof edit.start !== 'number' || typeof edit.end !== 'number' || edit.start > edit.end
      || !isSheetCellTextBoundary(edit.input, edit.start) || !isSheetCellTextBoundary(edit.input, edit.end)
      || typeof edit.field !== 'string' || !fontFields.includes(edit.field as SheetRichTextFontField)) throw new TypeError('局部文字格式范围或输入版本无效。')
    const field = edit.field as SheetRichTextFontField, current = edit.value
    if (current !== null && (field === 'family' ? typeof current !== 'string' || !current.trim()
      : field === 'size' ? typeof current !== 'number' || !Number.isFinite(current) || current <= 0
        : field === 'color' ? typeof current !== 'string'
          : field === 'script' ? !['baseline', 'subscript', 'superscript'].includes(String(current)) : typeof current !== 'boolean')) throw new TypeError('局部文字格式值无效。')
    previous = edit.at
    return { at: edit.at, input: edit.input, start: edit.start, end: edit.end, field, value: current as SheetRichTextFontValue }
  })
}

/** Split source entities only where a selected interval changes; an original ID is retained once. */
export function formatSheetCellRichTextRange(runs: ReadonlyArray<Record<string, unknown>>, text: string,
  start: number, end: number, field: SheetRichTextFontField, value: SheetRichTextFontValue): Record<string, unknown>[] | undefined {
  if (!sheetCellRichTextMatches(runs, text) || !isSheetCellTextBoundary(text, start)
    || !isSheetCellTextBoundary(text, end) || start > end) return undefined
  let offset = 0
  const result: Record<string, unknown>[] = []
  for (const run of runs) {
    const source = run.text as string, first = offset; offset += source.length
    const selectedStart = Math.max(first, start), selectedEnd = Math.min(offset, end)
    const styled = selectedStart < selectedEnd ? setSheetCellRichTextFont([run], field, value) : undefined
    if (!styled?.changed) { result.push(cloneModel(run)); continue }
    const parts: Record<string, unknown>[] = [
      { ...cloneModel(run), text: source.slice(0, selectedStart - first) },
      { ...cloneModel(styled.runs![0]!), text: source.slice(selectedStart - first, selectedEnd - first) },
      { ...cloneModel(run), text: source.slice(selectedEnd - first) },
    ].filter(part => part.text.length > 0)
    parts.forEach((part, index) => { if (index > 0) delete part.id })
    result.push(...parts)
  }
  return result
}

/** A plain transient preview needs the recorder's current value only. Callers
 * use this before reading a trace, and only when the draft has no formatting.
 * Author commits continue through the complete validated input trace. */
export function previewSheetCellPlainInput(cell: ExcelCellView | undefined, value: string,
  options: { numberFormat: string; overwrite?: boolean }): SheetCellInlineFormatReplay | undefined {
  if (!options.overwrite && cell?.richText?.length) return undefined
  const raw = !isSheetTextNumberFormat(options.numberFormat) && value.startsWith("'") ? value.slice(1) : value
  return { cell: { ...(cell ?? { value: '' }), formula: undefined, value: raw, rawValue: raw, richText: undefined } }
}

function inlineRawInput(input: string, options: SheetCellInlineReplayOptions): string {
  return !isSheetTextNumberFormat(options.numberFormat) && input.startsWith("'") ? input.slice(1) : input
}
function createInlineReplayState(cell: ExcelCellView | undefined, source: string,
  options: SheetCellInlineReplayOptions): InlineReplayState | undefined {
  const raw = inlineRawInput(source, options)
  if (!options.overwrite && cell?.richText?.length && !sheetCellRichTextMatches(cell.richText, raw)) return undefined
  const runs = !options.overwrite && cell?.richText?.length ? cell.richText.map(run => cloneModel(run)) : [{ text: raw }]
  return { editor: source, raw,
    runs, payloadBudget: JSON.stringify(runs).length * 2 }
}
function applyInlineReplayFormat(state: InlineReplayState, cell: ExcelCellView | undefined, format: SheetCellInlineFormatEdit): boolean {
  if (format.input !== state.editor) return false
  const prefix = state.editor.length - state.raw.length
  const start = Math.max(0, format.start - prefix), end = Math.max(0, format.end - prefix)
  if (start === end) {
    const typing = state.typing?.position === start ? state.typing : { position: start, font: {} }
    const view = { ...(cell ?? { value: '' }), value: state.raw, rawValue: state.raw, formula: undefined, richText: undefined }
    const effective = format.value ?? sheetCellFontValues(view, format.field)[0]
    state.typing = { ...typing, font: { ...typing.font, [format.field]: effective } }
    if (typeof effective === 'string') state.payloadBudget += effective.length * 12
  } else {
    const next = formatSheetCellRichTextRange(state.runs, state.raw, start, end, format.field, format.value)
    if (!next) return false
    state.runs = next; state.typing = undefined
    if (typeof format.value === 'string') state.payloadBudget += format.value.length * 12 * next.length
  }
  return true
}
/** Shared precise single-operation kernel for full command replay and the
 * transient incremental preview. Checkpoint arrays/runs remain immutable. */
function applyInlineReplayText(state: InlineReplayState, source: SheetCellTextEditOperation,
  sessionId: string, options: SheetCellInlineReplayOptions): boolean {
  const nextEditor = applySheetCellTextEdit(state.editor, source)
  if (nextEditor === undefined) return false
  const nextRaw = inlineRawInput(nextEditor, options)
  const projected = projectSheetCellInputEditTrace({ version: 1, sessionId, source: state.editor, operations: [source] },
    state.raw, nextRaw, isSheetTextNumberFormat(options.numberFormat))
  if (!projected) return false
  for (const operation of projected) {
    if (operation.end > operation.start) {
      let offset = 0
      for (let index = 0; index < state.runs.length; index++) {
        const run = state.runs[index]!, end = offset + (run.text as string).length
        if (offset <= operation.start && end > operation.start) {
          state.emptyDonor = cloneModel(run); state.emptyDonorPosition = index; break
        }
        offset = end
      }
    }
    const next = applySheetCellTextEdit(state.raw, operation)
    if (next === undefined) return false
    const runs = spliceSheetCellRichText(state.runs, state.raw, operation, state.emptyDonor, state.emptyDonorPosition)
    if (!runs) return false
    state.runs = runs
    if (state.typing && operation.start === state.typing.position && operation.text) {
      for (const field of fontFields) {
        const value = state.typing.font[field]
        if (value === undefined) continue
        const styled = formatSheetCellRichTextRange(state.runs, next, operation.start, operation.start + operation.text.length, field, value)
        if (!styled) return false
        state.runs = styled
      }
    }
    if (state.typing) {
      let position = state.typing.position
      if (operation.end <= position) position += operation.text.length - (operation.end - operation.start)
      else if (operation.start <= position) position = operation.start + operation.text.length
      state.typing = { ...state.typing, position }
    }
    state.raw = next
  }
  state.editor = nextEditor
  return true
}
function inlineReplayResult(cell: ExcelCellView | undefined, state: InlineReplayState,
  options: SheetCellInlineReplayOptions, detached = false): SheetCellInlineFormatReplay {
  const styled = !!cell?.richText?.length && !options.overwrite
    || state.runs.some(run => Object.keys(run).some(key => key !== 'text'))
  const richText = styled ? detached ? state.runs.map(run => cloneModel(run)) : state.runs : undefined
  return { cell: { ...(cell ?? { value: '' }), formula: undefined, value: state.raw, rawValue: state.raw, richText },
    ...(state.typing ? { typing: detached ? cloneModel(state.typing) : state.typing } : {}) }
}

/** Interleave style operations with the precise input trace. Command commits
 * validate every text and formatting interval, independently of preview caches. */
export function replaySheetCellInlineFormats(cell: ExcelCellView | undefined, trace: SheetCellInputEditTrace,
  formats: readonly SheetCellInlineFormatEdit[], options: SheetCellInlineReplayOptions): SheetCellInlineFormatReplay | undefined {
  const state = createInlineReplayState(cell, trace.source, options)
  if (!state) return undefined
  let formatIndex = 0
  for (let at = 0; at <= trace.operations.length; at++) {
    while (formats[formatIndex]?.at === at) if (!applyInlineReplayFormat(state, cell, formats[formatIndex++]!)) return undefined
    const source = trace.operations[at]
    if (source && !applyInlineReplayText(state, source, trace.sessionId, options)) return undefined
  }
  if (formatIndex !== formats.length || state.raw !== inlineRawInput(state.editor, options)) return undefined
  return inlineReplayResult(cell, state, options)
}

/** Derived preview owner. The input recorder and formatting draft remain the
 * only transient author history. A bounded checkpoint tail replays edits from
 * the first changed boundary, including undo/redo and IME candidate rewrites. */
export class SheetCellInlinePreviewOwner {
  private recorder?: SheetCellInputEditRecorder
  private draft?: SheetCellInlineFormatDraft
  private sourceCell?: ExcelCellView
  private sessionId?: string
  private source?: string
  private options?: SheetCellInlineReplayOptions
  private recorderRevision = -1
  private formatRevision = -1
  private checkpoints = new Map<number, InlineReplayState>()
  private initial?: InlineReplayState
  private rendered?: InlineReplayState

  reset(): void {
    this.recorder = undefined; this.draft = undefined; this.sourceCell = undefined
    this.sessionId = undefined; this.source = undefined; this.options = undefined
    this.recorderRevision = -1; this.formatRevision = -1
    this.checkpoints.clear(); this.initial = undefined; this.rendered = undefined
  }

  preview(cell: ExcelCellView | undefined, recorder: SheetCellInputEditRecorder,
    draft: SheetCellInlineFormatDraft, options: SheetCellInlineReplayOptions): SheetCellInlineFormatReplay | undefined {
    draft.reconcileRecorder(recorder)
    if (this.recorder !== recorder || this.draft !== draft || this.sourceCell !== cell
      || this.sessionId !== recorder.sessionId || this.source !== recorder.source
      || this.options?.numberFormat !== options.numberFormat || this.options?.overwrite !== options.overwrite
      || this.options?.sourceRevision !== options.sourceRevision) {
      this.reset()
      this.recorder = recorder; this.draft = draft; this.sourceCell = cell
      this.sessionId = recorder.sessionId; this.source = recorder.source; this.options = { ...options }
      this.initial = createInlineReplayState(cell, recorder.source, options)
    }
    if (!this.initial) return undefined
    if (this.rendered && this.recorderRevision === recorder.revision && this.formatRevision === draft.revision) {
      return inlineReplayResult(cell, this.rendered, options, true)
    }
    const textChange = recorder.previewChangeSince(this.recorderRevision)
    const formatStart = draft.previewChangeSince(this.formatRevision)
    const dirty = Math.min(textChange.start, formatStart, recorder.operationCount)
    let boundary = 0, checkpoint = this.initial
    for (const [at, saved] of this.checkpoints) if (at <= dirty && at >= boundary) { boundary = at; checkpoint = saved }
    for (const at of this.checkpoints.keys()) if (at >= boundary) this.checkpoints.delete(at)
    const state = { ...checkpoint }
    const formats = draft.previewFormatsFrom(boundary, recorder)
    let formatIndex = 0
    for (let at = boundary; at <= recorder.operationCount; at++) {
      this.retainCheckpoint(at, state)
      while (formats[formatIndex]?.at === at) if (!applyInlineReplayFormat(state, cell, formats[formatIndex++]!)) return this.fail()
      if (at < recorder.operationCount) {
        const operation = recorder.previewOperationAt(at)
        if (!operation || !applyInlineReplayText(state, operation, recorder.sessionId, options)) return this.fail()
      }
    }
    if (formatIndex !== formats.length || state.editor !== recorder.value) return this.fail()
    this.rendered = state; this.recorderRevision = recorder.revision; this.formatRevision = draft.revision
    return inlineReplayResult(cell, state, options, true)
  }

  private fail(): undefined { this.reset(); return undefined }

  private retainCheckpoint(at: number, state: InlineReplayState): void {
    this.checkpoints.set(at, { ...state })
    // Conservative retained UTF-16/runs estimate. These are cache budgets,
    // never a limit on supported input or a measured performance threshold.
    let bytes = 0
    const size = (value: InlineReplayState) => value.payloadBudget + (value.editor.length + value.raw.length) * 2 + value.runs.length * 256
    for (const value of this.checkpoints.values()) bytes += size(value)
    while (this.checkpoints.size > 16 || bytes > 8 * 1024 * 1024 && this.checkpoints.size > 1) {
      const first = this.checkpoints.keys().next().value
      if (first === undefined) break
      const value = this.checkpoints.get(first)!
      bytes -= size(value)
      this.checkpoints.delete(first)
    }
  }
}

export function sheetInlineFontChangeForAction(action: SheetFontFormatAction, cell: ExcelCellView | undefined,
  selection: { start: number; end: number }, typing?: SheetCellInlineFormatReplay['typing']): Pick<SheetCellInlineFormatEdit, 'field' | 'value'> | undefined {
  if (action.kind === 'color') return action.field === 'color' ? { field: 'color', value: action.value } : undefined
  if (action.kind === 'family' || action.kind === 'size') return { field: action.kind, value: action.value }
  if (action.kind === 'script') return { field: 'script', value: action.value }
  if (action.kind === 'script-toggle') {
    const current = selection.start === selection.end && typing?.position === selection.start ? typing.font.script : undefined
    const values = current === undefined ? sheetCellFontValues(cell, 'script', selection) : [current]
    return { field: 'script', value: values.every(value => value === action.value) ? 'baseline' : action.value }
  }
  const field = action.kind === 'mark' ? action.field : 'size'
  const caretValue = selection.start === selection.end && typing?.position === selection.start ? typing.font[field] : undefined
  const values = caretValue === undefined ? sheetCellFontValues(cell, field, selection) : [caretValue]
  if (action.kind === 'mark') return { field, value: action.value === null ? null : action.value ?? !values.every(value => value === true) }
  // Fixed Range steppers apply the default when no single run contains the selected interval.
  if (values.length > 1) return { field: 'size', value: 11 }
  return { field: 'size', value: nextSheetFontFormatSize(typeof values[0] === 'number' ? values[0] : cell?.fontSize ?? 11, action.direction) }
}

interface AnchoredFormat { edit: SheetCellInlineFormatEdit; prefix: SheetCellTextEditOperation[] }
/** Transient formatting follows native text undo/redo and drops entries belonging to an abandoned text branch. */
export class SheetCellInlineFormatDraft {
  private entries: AnchoredFormat[] = []
  private undone: AnchoredFormat[] = []
  private formatRevision = 0
  private previewChanges: Array<{ revision: number; start: number }> = []
  private previewRecorder?: SheetCellInputEditRecorder
  private previewRecorderRevision = -1
  get hasFormatting(): boolean { return this.entries.length > 0 || this.undone.length > 0 }
  get revision(): number { return this.formatRevision }
  previewChangeSince(revision: number): number {
    const first = this.previewChanges[0]
    if (!Number.isSafeInteger(revision) || revision < 0 || revision > this.formatRevision
      || first !== undefined && revision < first.revision - 1) return 0
    let start = Infinity
    for (const change of this.previewChanges) if (change.revision > revision) start = Math.min(start, change.start)
    return start
  }
  /** Reconcile only the changed tail of captured format prefixes. Ordinary
   * typing after a format does not rescan its complete earlier text history. */
  reconcileRecorder(recorder: SheetCellInputEditRecorder): void {
    if (this.previewRecorder === recorder && this.previewRecorderRevision === recorder.revision) return
    const change = recorder.previewChangeSince(this.previewRecorder === recorder ? this.previewRecorderRevision : -1)
    const keep = (entry: AnchoredFormat): boolean => {
      const overlap = Math.min(entry.prefix.length, recorder.operationCount)
      for (let index = Math.min(change.start, overlap); index < overlap; index++) {
        if (!recorder.previewOperationMatches(index, entry.prefix[index]!)) return false
      }
      return true
    }
    let changedAt = Infinity
    const prune = (entries: AnchoredFormat[]) => entries.filter(entry => {
      if (keep(entry)) return true
      changedAt = Math.min(changedAt, entry.edit.at); return false
    })
    this.entries = prune(this.entries); this.undone = prune(this.undone)
    this.previewRecorder = recorder; this.previewRecorderRevision = recorder.revision
    if (changedAt !== Infinity) this.markPreviewChange(changedAt)
  }
  previewFormatsFrom(at: number, recorder: SheetCellInputEditRecorder): SheetCellInlineFormatEdit[] {
    this.reconcileRecorder(recorder)
    return this.entries.filter(entry => entry.edit.at >= at && entry.edit.at <= recorder.operationCount)
      .map(entry => ({ ...entry.edit })).sort((first, second) => first.at - second.at)
  }
  canUndoRecorder(recorder: SheetCellInputEditRecorder): boolean {
    this.reconcileRecorder(recorder)
    return this.entries.some(entry => entry.edit.at === recorder.operationCount)
  }
  canRedoRecorder(recorder: SheetCellInputEditRecorder): boolean {
    this.reconcileRecorder(recorder)
    return this.undone.at(-1)?.edit.at === recorder.operationCount
  }
  canUndo(trace: SheetCellInputEditTrace): boolean {
    return this.entries.some(entry => entry.edit.at === trace.operations.length
      && entry.prefix.every((operation, index) => sameSheetCellTextEdit(operation, trace.operations[index])))
  }
  canRedo(trace: SheetCellInputEditTrace): boolean {
    const entry = this.undone.at(-1)
    return !!entry && entry.edit.at === trace.operations.length && entry.prefix.every((operation, index) => sameSheetCellTextEdit(operation, trace.operations[index]))
  }
  formats(trace: SheetCellInputEditTrace): SheetCellInlineFormatEdit[] {
    return this.entries.filter(entry => entry.edit.at <= trace.operations.length
      && entry.prefix.every((operation, index) => sameSheetCellTextEdit(operation, trace.operations[index])))
      .map(entry => ({ ...entry.edit })).sort((left, right) => left.at - right.at)
  }
  reconcile(trace: SheetCellInputEditTrace): void {
    if (!this.hasFormatting) return
    const matches = (entry: AnchoredFormat): boolean => {
      const length = Math.min(entry.prefix.length, trace.operations.length)
      for (let index = 0; index < length; index++) if (!sameSheetCellTextEdit(entry.prefix[index], trace.operations[index])) return false
      return true
    }
    let changedAt = Infinity
    const prune = (entries: AnchoredFormat[]) => entries.filter(entry => {
      if (matches(entry)) return true
      changedAt = Math.min(changedAt, entry.edit.at); return false
    })
    this.entries = prune(this.entries); this.undone = prune(this.undone)
    this.previewRecorder = undefined; this.previewRecorderRevision = -1
    if (changedAt !== Infinity) this.markPreviewChange(changedAt)
  }
  append(trace: SheetCellInputEditTrace, edit: SheetCellInlineFormatEdit): void {
    this.reconcile(trace)
    this.entries = this.entries.filter(entry => entry.edit.at <= trace.operations.length)
    this.entries.push({ edit: { ...edit }, prefix: trace.operations.map(operation => ({ ...operation })) })
    this.undone = []
    this.markPreviewChange(edit.at)
  }
  undo(trace: SheetCellInputEditTrace): boolean {
    this.reconcile(trace)
    let index = this.entries.length - 1
    while (index >= 0 && this.entries[index]!.edit.at !== trace.operations.length) index--
    if (index < 0) return false
    this.undone.push(this.entries.splice(index, 1)[0]!)
    this.markPreviewChange(trace.operations.length)
    return true
  }
  redo(trace: SheetCellInputEditTrace): boolean {
    this.reconcile(trace)
    const entry = this.undone.at(-1)
    if (!entry || entry.edit.at !== trace.operations.length) return false
    this.undone.pop(); this.entries.push(entry)
    this.markPreviewChange(entry.edit.at)
    return true
  }
  private markPreviewChange(start: number): void {
    this.formatRevision++
    this.previewChanges.push({ revision: this.formatRevision, start })
    if (this.previewChanges.length > 64) this.previewChanges.shift()
  }
}
