import { createCell, type CellStyle, type SpreadsheetCell, type WorkbookModel } from '../domain/model.ts'
import { cloneModel } from '../domain/serialization.ts'
import { yieldHostTask } from '../platform/host-task-yield'
import { ComputeError } from './errors.ts'
import { isRecord } from './protocol.ts'
import { FORMULA_CELL_STRIDE, FORMULA_NO_STRING, FORMULA_WORKBOOK_VERSION, formulaWorkbookByteLength, formulaWorkbookViews,
  type FormulaWorkbookSnapshot } from './formula-workbook-protocol.ts'

export const yieldFormulaHost = yieldHostTask
export function validateFormulaSnapshot(value: unknown): asserts value is FormulaWorkbookSnapshot {
  if (!isRecord(value) || value.version !== FORMULA_WORKBOOK_VERSION || !(value.positions instanceof Uint32Array)
    || !(value.values instanceof Float64Array) || !(value.states instanceof Uint8Array) || !(value.stringOffsets instanceof Uint32Array)
    || !(value.stringBytes instanceof Uint8Array) || !(value.metadataBytes instanceof Uint8Array)
    || value.positions.length !== value.values.length * FORMULA_CELL_STRIDE || value.states.length !== value.values.length
    || value.values.length > 16_000_000 || value.stringOffsets.length < 1) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式工作簿 TypedArray 快照无效')
  for (const view of formulaWorkbookViews(value as unknown as FormulaWorkbookSnapshot)) {
    if (!(view.buffer instanceof ArrayBuffer) || view.byteOffset !== 0 || view.byteLength !== view.buffer.byteLength) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式快照必须独占可转移 ArrayBuffer')
    try { new Uint8Array(view.buffer) } catch { throw new ComputeError('COMPUTE_INVALID_INPUT', '公式快照缓冲区已转移') }
  }
}
function encodeJson(value: unknown, budget: number): Uint8Array {
  const text = JSON.stringify(value)
  if (text.length > budget) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式控制数据超过快照预算')
  const bytes = new TextEncoder().encode(text)
  if (bytes.byteLength > budget) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式 UTF-8 控制数据超过快照预算')
  return bytes
}

/** Serializes JSON-only domain metadata and deduplicated styles separately
 * from cell coordinates and numeric blocks. The six outbound buffers are owned
 * by this snapshot; no WASM linear memory is transferred. */
export async function encodeFormulaWorkbook(workbook: WorkbookModel, budget: number,
  check: () => void = () => {}, yieldHost: () => Promise<void> = yieldFormulaHost): Promise<FormulaWorkbookSnapshot> {
  if (!workbook || workbook.kind !== 'workbook' || !Array.isArray(workbook.sheets) || !Number.isSafeInteger(budget) || budget <= 0) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式工作簿或快照预算无效')
  let count = 0
  for (const sheet of workbook.sheets) for (const key in sheet.cells) if (Object.hasOwn(sheet.cells, key)) {
    count++
    if (count % 4096 === 0) { await yieldHost(); check() }
  }
  if (count > 16_000_000 || count * 41 > budget) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式源单元格超过快照预算')
  const positions = new Uint32Array(count * FORMULA_CELL_STRIDE), values = new Float64Array(count), states = new Uint8Array(count)
  const styles: CellStyle[] = [], details: Array<Record<string, unknown>> = [], strings: string[] = []
  const styleIds = new Map<string, number>(), detailIds = new Map<string, number>(), stringIds = new Map<string, number>()
  const styleObjects = new WeakMap<CellStyle, number>()
  let textEstimate = 0, index = 0
  const textId = (text: string | null | undefined) => {
    if (text == null) return FORMULA_NO_STRING
    const present = stringIds.get(text)
    if (present !== undefined) return present
    const id = strings.length; textEstimate += text.length * 3 + 4
    if (count * 41 + textEstimate > budget) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式源文本超过快照预算')
    stringIds.set(text, id); strings.push(text); return id
  }
  for (let sheetIndex = 0; sheetIndex < workbook.sheets.length; sheetIndex++) {
    const sheet = workbook.sheets[sheetIndex]!
    for (const key in sheet.cells) {
      if (!Object.hasOwn(sheet.cells, key)) continue
      check()
      const cell = sheet.cells[key]!
      let styleId = styleObjects.get(cell.style)
      if (styleId === undefined) {
        const styleJson = JSON.stringify(cell.style), existing = styleIds.get(styleJson)
        styleId = existing ?? styles.length
        if (existing === undefined) { styleIds.set(styleJson, styleId); styles.push(cell.style) }
        styleObjects.set(cell.style, styleId)
      }
      const { id: _id, row: _row, col: _col, value: _value, formula: _formula, display: _display, style: _style, ...detail } = cell
      const detailJson = JSON.stringify(detail), existingDetail = detailIds.get(detailJson), detailId = existingDetail ?? details.length
      if (existingDetail === undefined) { detailIds.set(detailJson, detailId); details.push(detail) }
      const offset = index * FORMULA_CELL_STRIDE
      positions.set([sheetIndex, cell.row, cell.col, styleId, detailId,
        typeof cell.value === 'string' ? textId(cell.value) : FORMULA_NO_STRING, textId(cell.formula), textId(cell.display)], offset)
      states[index] = cell.value === null ? 0 : typeof cell.value === 'number' ? 1 : typeof cell.value === 'string' ? 2 : 3
      values[index] = typeof cell.value === 'number' ? cell.value : typeof cell.value === 'boolean' ? Number(cell.value) : 0
      index++
      if (index % 512 === 0) { await yieldHost(); check() }
    }
  }
  const chunks: Uint8Array[] = [], stringOffsets = new Uint32Array(strings.length + 1), encoder = new TextEncoder()
  let textLength = 0
  for (let index = 0; index < strings.length; index++) {
    const bytes = encoder.encode(strings[index]!); chunks.push(bytes); textLength += bytes.length; stringOffsets[index + 1] = textLength
    if (count * 41 + textLength + stringOffsets.byteLength > budget) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式文本缓冲区超过快照预算')
    if (index % 512 === 0) { await yieldHost(); check() }
  }
  const stringBytes = new Uint8Array(textLength)
  for (let index = 0; index < chunks.length; index++) {
    stringBytes.set(chunks[index]!, stringOffsets[index]!)
    if (index % 512 === 0) { await yieldHost(); check() }
  }
  const header = { ...workbook, sheets: workbook.sheets.map(sheet => ({ ...sheet, cells: undefined })) }
  const metadataBytes = encodeJson({ workbook: header, styles, details }, budget - count * 41 - textLength - stringOffsets.byteLength)
  const snapshot = { version: FORMULA_WORKBOOK_VERSION, positions, values, states, stringOffsets, stringBytes, metadataBytes }
  if (formulaWorkbookByteLength(snapshot) > budget) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式快照总字节超过预算')
  return snapshot
}

export async function decodeFormulaWorkbook(snapshot: FormulaWorkbookSnapshot, budget: number,
  check: () => void = () => {}, yieldHost: () => Promise<void> = yieldFormulaHost): Promise<WorkbookModel> {
  validateFormulaSnapshot(snapshot)
  check()
  if (formulaWorkbookByteLength(snapshot) > budget) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '公式入站快照超过预算')
  const decoder = new TextDecoder('utf-8', { fatal: true }), metadata: unknown = JSON.parse(decoder.decode(snapshot.metadataBytes))
  check()
  if (!isRecord(metadata) || !isRecord(metadata.workbook) || metadata.workbook.kind !== 'workbook' || !Array.isArray(metadata.workbook.sheets)
    || !Array.isArray(metadata.styles) || !Array.isArray(metadata.details)) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式快照结构元数据无效')
  const workbook = metadata.workbook as unknown as WorkbookModel
  const ids = new Set<string>()
  for (const sheet of workbook.sheets) {
    if (!sheet || typeof sheet.id !== 'string' || !sheet.id || ids.has(sheet.id) || typeof sheet.name !== 'string') throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式工作表标识无效')
    ids.add(sheet.id); sheet.cells = Object.create(null)
  }
  const strings: string[] = []
  if (snapshot.stringOffsets[0] !== 0 || snapshot.stringOffsets.at(-1) !== snapshot.stringBytes.length) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式文本边界无效')
  for (let index = 0; index + 1 < snapshot.stringOffsets.length; index++) {
    const start = snapshot.stringOffsets[index]!, end = snapshot.stringOffsets[index + 1]!
    if (end < start || end > snapshot.stringBytes.length) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式文本偏移无效')
    strings.push(decoder.decode(snapshot.stringBytes.subarray(start, end)))
    if (index % 512 === 0) { await yieldHost(); check() }
  }
  const string = (id: number, required = false) => {
    if (id === FORMULA_NO_STRING && !required) return null
    if (id >= strings.length) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式文本索引无效')
    return strings[id]!
  }
  for (let index = 0; index < snapshot.values.length; index++) {
    check()
    const offset = index * FORMULA_CELL_STRIDE, [sheetIndex, row, col, styleId, detailId, textId, formulaId, displayId] = snapshot.positions.subarray(offset, offset + FORMULA_CELL_STRIDE)
    const sheet = workbook.sheets[sheetIndex!], style = metadata.styles[styleId!], detail = metadata.details[detailId!]
    if (!sheet || row! >= 1_048_576 || col! >= 16_384 || !isRecord(style) || !isRecord(style.font) || !isRecord(detail)
      || ['id', 'row', 'col', 'value', 'formula', 'display', 'style'].some(key => Object.hasOwn(detail, key))) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式单元格坐标、样式或详情无效')
    const state = snapshot.states[index]!, numeric = snapshot.values[index]!
    if (state > 3 || (state === 1 && !Number.isFinite(numeric)) || (state === 3 && numeric !== 0 && numeric !== 1)) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式单元格数值状态无效')
    const value = state === 0 ? null : state === 1 ? numeric : state === 2 ? string(textId!, true) : Boolean(numeric)
    const cell = { ...createCell(row!, col!, value), ...cloneModel(detail), style: cloneModel(style) as unknown as CellStyle,
      formula: string(formulaId!), display: string(displayId!, true)! } as SpreadsheetCell
    if (sheet.cells[cell.id]) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式快照包含重复单元格')
    sheet.cells[cell.id] = cell
    if (index % 512 === 0) { await yieldHost(); check() }
  }
  return workbook
}

export function cloneFormulaSnapshot(snapshot: FormulaWorkbookSnapshot): FormulaWorkbookSnapshot {
  return { version: snapshot.version, positions: snapshot.positions.slice(), values: snapshot.values.slice(), states: snapshot.states.slice(),
    stringOffsets: snapshot.stringOffsets.slice(), stringBytes: snapshot.stringBytes.slice(), metadataBytes: snapshot.metadataBytes.slice() }
}
