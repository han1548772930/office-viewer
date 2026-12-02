import { ComputeError } from './errors.ts'
import { isRecord } from './protocol.ts'
import { yieldFormulaHost } from './formula-workbook-codec.ts'
import type { SheetNumberFormatCells } from './sheet-range-protocol.ts'
import type { SheetNumberFormatCellInput } from '../features/sheet-workbench/sheet-number-format-command.ts'

export function validateSheetNumberFormatCells(value: unknown): asserts value is SheetNumberFormatCells {
  if (!isRecord(value) || Object.keys(value).some(key => !['rows', 'columns', 'patternIndices', 'patternOffsets', 'patternBytes'].includes(key))
    || !(value.rows instanceof Uint32Array) || !(value.columns instanceof Uint32Array) || !(value.patternIndices instanceof Uint32Array)
    || !(value.patternOffsets instanceof Uint32Array) || !(value.patternBytes instanceof Uint8Array)) throw new ComputeError('COMPUTE_INVALID_INPUT', '数字格式坐标和字典必须使用独立 TypedArray')
  const { rows, columns, patternIndices, patternOffsets, patternBytes } = value
  if (rows.length !== columns.length || rows.length !== patternIndices.length || !patternOffsets.length
    || patternOffsets[0] !== 0 || patternOffsets[patternOffsets.length - 1] !== patternBytes.length
    || (rows.length > 0 && patternOffsets.length < 2) || patternOffsets.length > rows.length + 1) throw new ComputeError('COMPUTE_INVALID_INPUT', '数字格式字典的长度或偏移无效')
  for (let index = 0; index < rows.length; index++) if (rows[index]! >= 1_048_576 || columns[index]! >= 16_384 || patternIndices[index]! >= patternOffsets.length - 1) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '数字格式坐标或字典索引越界')
  }
  for (let index = 1; index < patternOffsets.length; index++) if (patternOffsets[index]! <= patternOffsets[index - 1]!) throw new ComputeError('COMPUTE_INVALID_INPUT', '数字格式字典偏移必须递增')
}

export async function encodeSheetNumberFormatCells(values: readonly SheetNumberFormatCellInput[], maxBytes: number, check: () => void): Promise<SheetNumberFormatCells> {
  check()
  if (!Number.isSafeInteger(values.length * 12) || values.length * 12 + 4 > maxBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '数字格式坐标超过任务预算')
  const rows = new Uint32Array(values.length), columns = new Uint32Array(values.length), patternIndices = new Uint32Array(values.length)
  const dictionary = new Map<string, number>(), parts: Uint8Array[] = [], offsets = [0], encoder = new TextEncoder()
  let byteLength = 0
  for (let index = 0; index < values.length; index++) {
    const value = values[index]!
    if (!value || !Number.isSafeInteger(value.row) || value.row < 0 || value.row >= 1_048_576
      || !Number.isSafeInteger(value.col) || value.col < 0 || value.col >= 16_384
      || value.pattern !== undefined && value.pattern !== null && typeof value.pattern !== 'string') throw new ComputeError('COMPUTE_INVALID_INPUT', '数字格式单元格参数无效')
    rows[index] = value.row; columns[index] = value.col
    const pattern = value.pattern === null || value.pattern === undefined || value.pattern === '' ? 'General' : value.pattern
    let id = dictionary.get(pattern)
    if (id === undefined) {
      const bytes = encoder.encode(pattern)
      byteLength += bytes.length
      if (values.length * 12 + (offsets.length + 1) * 4 + byteLength > maxBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '数字格式字典超过任务预算')
      id = dictionary.size; dictionary.set(pattern, id); parts.push(bytes); offsets.push(byteLength)
    }
    patternIndices[index] = id
    if (index % 512 === 511) { await yieldFormulaHost(); check() }
  }
  const patternBytes = new Uint8Array(byteLength)
  let offset = 0
  for (let index = 0; index < parts.length; index++) {
    const bytes = parts[index]!
    patternBytes.set(bytes, offset); offset += bytes.length
    if (index % 512 === 511) { await yieldFormulaHost(); check() }
  }
  check()
  return { rows, columns, patternIndices, patternOffsets: Uint32Array.from(offsets), patternBytes }
}

export async function decodeSheetNumberFormatCells(value: SheetNumberFormatCells, check: () => void, yieldWorker: () => Promise<void>): Promise<SheetNumberFormatCellInput[]> {
  validateSheetNumberFormatCells(value)
  const dictionary: string[] = [], decoder = new TextDecoder('utf-8', { fatal: true })
  for (let index = 0; index + 1 < value.patternOffsets.length; index++) {
    dictionary.push(decoder.decode(value.patternBytes.subarray(value.patternOffsets[index]!, value.patternOffsets[index + 1]!)))
    if (index % 512 === 511) { await yieldWorker(); check() }
  }
  const values: SheetNumberFormatCellInput[] = []
  for (let index = 0; index < value.rows.length; index++) {
    values.push({ row: value.rows[index]!, col: value.columns[index]!, pattern: dictionary[value.patternIndices[index]!]! })
    if (index % 512 === 511) { await yieldWorker(); check() }
  }
  check(); return values
}
