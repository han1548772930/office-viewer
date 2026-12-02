import { ComputeError } from './errors.ts'
import { isRecord } from './protocol.ts'
import { yieldFormulaHost } from './formula-workbook-codec.ts'
import type { CellStyle } from '../domain/model.ts'
import { assertSheetFormatPainterSource, type SheetFormatPainterSource } from '../features/sheet-workbench/sheet-format-painter.ts'
import type { SheetFormatPainterSourceBytes } from './sheet-range-protocol.ts'

export function validateSheetFormatPainterSourceBytes(value: unknown): asserts value is SheetFormatPainterSourceBytes {
  if (!isRecord(value) || Object.keys(value).some(key => !['styleCount', 'rows', 'columns', 'styleIndices', 'styleOffsets', 'styleBytes', 'controlBytes'].includes(key))
    || !Number.isSafeInteger(value.styleCount) || (value.styleCount as number) < 0
    || !(value.rows instanceof Uint32Array) || !(value.columns instanceof Uint32Array) || !(value.styleIndices instanceof Uint32Array)
    || !(value.styleOffsets instanceof Uint32Array) || !(value.styleBytes instanceof Uint8Array) || !(value.controlBytes instanceof Uint8Array)) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '格式刷源坐标、样式字典和控制必须使用 TypedArray')
  }
  const { rows, columns, styleIndices, styleOffsets, styleBytes, controlBytes } = value
  if (rows.length !== columns.length || rows.length !== styleIndices.length || !styleOffsets.length || !controlBytes.length
    || value.styleCount !== styleOffsets.length - 1
    || styleOffsets[0] !== 0 || styleOffsets[styleOffsets.length - 1] !== styleBytes.length || styleOffsets.length > rows.length + 1
    || rows.length > 0 && styleOffsets.length < 2) throw new ComputeError('COMPUTE_INVALID_INPUT', '格式刷源字典的长度或偏移无效')
  const positions = new Set<number>()
  for (let index = 0; index < rows.length; index++) {
    const key = rows[index]! * 16_384 + columns[index]!
    if (rows[index]! >= 1_048_576 || columns[index]! >= 16_384 || styleIndices[index]! >= styleOffsets.length - 1 || positions.has(key)) {
      throw new ComputeError('COMPUTE_INVALID_INPUT', '格式刷源坐标重复、越界或字典索引无效')
    }
    positions.add(key)
  }
  for (let index = 1; index < styleOffsets.length; index++) if (styleOffsets[index]! <= styleOffsets[index - 1]!) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '格式刷样式字典偏移必须严格递增')
  }
}

export async function encodeSheetFormatPainterSource(source: SheetFormatPainterSource, maxBytes: number, check: () => void): Promise<SheetFormatPainterSourceBytes> {
  check()
  if (!source || !isRecord(source.styles)) throw new ComputeError('COMPUTE_INVALID_INPUT', '格式刷源快照无效')
  let count = 0
  for (const key in source.styles) if (Object.hasOwn(source.styles, key)) {
    count++
    if (count * 12 + 4 > maxBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '格式刷源坐标超过任务预算')
    if (count % 512 === 0) { await yieldFormulaHost(); check() }
  }
  const { styles: _styles, ...control } = source, encoder = new TextEncoder()
  const controlJson = JSON.stringify(control)
  if (controlJson.length + count * 12 + 4 > maxBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '格式刷源控制超过任务预算')
  const controlBytes = encoder.encode(controlJson)
  const rows = new Uint32Array(count), columns = new Uint32Array(count), styleIndices = new Uint32Array(count)
  const dictionary = new Map<string, number>(), parts: Uint8Array[] = [], offsets = [0]
  let byteLength = 0, index = 0
  for (const key in source.styles) if (Object.hasOwn(source.styles, key)) {
    const match = /^(0|[1-9]\d*):(0|[1-9]\d*)$/.exec(key)
    if (!match || !Number.isSafeInteger(Number(match[1])) || !Number.isSafeInteger(Number(match[2]))
      || Number(match[1]) >= 1_048_576 || Number(match[2]) >= 16_384) throw new ComputeError('COMPUTE_INVALID_INPUT', '格式刷源样式坐标无效')
    rows[index] = Number(match[1]); columns[index] = Number(match[2])
    const json = JSON.stringify(source.styles[key])
    if (typeof json !== 'string' || json.length + controlBytes.length + count * 12 + byteLength + offsets.length * 4 > maxBytes) {
      throw new ComputeError('COMPUTE_MEMORY_LIMIT', '格式刷源样式超过任务预算')
    }
    let id = dictionary.get(json)
    if (id === undefined) {
      const bytes = encoder.encode(json); byteLength += bytes.length
      if (controlBytes.length + count * 12 + byteLength + (offsets.length + 1) * 4 > maxBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '格式刷源样式字典超过任务预算')
      id = dictionary.size; dictionary.set(json, id); parts.push(bytes); offsets.push(byteLength)
    }
    styleIndices[index++] = id
    if (index % 512 === 0) { await yieldFormulaHost(); check() }
  }
  const styleBytes = new Uint8Array(byteLength)
  let offset = 0
  for (let index = 0; index < parts.length; index++) {
    const bytes = parts[index]!; styleBytes.set(bytes, offset); offset += bytes.length
    if (index % 512 === 511) { await yieldFormulaHost(); check() }
  }
  check()
  return { styleCount: dictionary.size, rows, columns, styleIndices, styleOffsets: Uint32Array.from(offsets), styleBytes, controlBytes }
}

export async function decodeSheetFormatPainterSource(value: SheetFormatPainterSourceBytes, check: () => void,
  yieldWorker: () => Promise<void>): Promise<SheetFormatPainterSource> {
  validateSheetFormatPainterSourceBytes(value); check()
  const decoder = new TextDecoder('utf-8', { fatal: true }), control: unknown = JSON.parse(decoder.decode(value.controlBytes))
  if (!isRecord(control) || Object.keys(control).some(key => !['range', 'merges', 'conditional', 'inheritedStyles'].includes(key))) {
    throw new ComputeError('COMPUTE_INVALID_INPUT', '格式刷源控制字段无效')
  }
  const styles: Record<string, CellStyle> = Object.create(null), dictionary: CellStyle[] = []
  for (let index = 0; index + 1 < value.styleOffsets.length; index++) {
    dictionary.push(JSON.parse(decoder.decode(value.styleBytes.subarray(value.styleOffsets[index]!, value.styleOffsets[index + 1]!))) as CellStyle)
    if (index % 512 === 511) { await yieldWorker(); check() }
  }
  for (let index = 0; index < value.rows.length; index++) {
    styles[`${value.rows[index]}:${value.columns[index]}`] = dictionary[value.styleIndices[index]!]!
    if (index % 512 === 511) { await yieldWorker(); check() }
  }
  const source = { ...control, styles } as unknown as SheetFormatPainterSource
  assertSheetFormatPainterSource(source); check(); return source
}
