import { WORKBOOK_EXTERNAL_LINK_LIMIT } from '../domain/sheet-external-links.ts'
import type { FormulaCapturedArea, FormulaCustomArgument, FormulaCustomCall, FormulaCustomCapture, FormulaCustomEvaluationState, FormulaCustomResult } from '../features/formula/formula-custom-runtime.ts'
import type { FormulaNode, FormulaRangeReference, FormulaReference, FormulaValue } from '../features/formula/formula-types.ts'
import type { FormulaCustomCallPacket, FormulaCustomCapturePacket, FormulaCustomLambdaPacket, FormulaCustomResultPacket, FormulaCustomValueSlice } from './formula-custom-protocol.ts'
import { decodeFormulaValues, encodeFormulaValues, formulaValueBufferBytes, formulaValueBufferViews, readFormulaValueBuffer, type FormulaCodecYield } from './formula-value-buffer.ts'
import { ComputeError } from './errors.ts'
import { isRecord } from './protocol.ts'

export const customCallViews = (packet: FormulaCustomCallPacket) => [...formulaValueBufferViews(packet.data), packet.statePositions]
export const customCallBytes = (packet: FormulaCustomCallPacket) => formulaValueBufferBytes(packet.data) + packet.statePositions.byteLength
export const customResultViews = (packet: FormulaCustomResultPacket) => formulaValueBufferViews(packet.data)
export const customResultBytes = (packet: FormulaCustomResultPacket) => formulaValueBufferBytes(packet.data)
function invalid(): never { throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '自定义公式参数、闭包或返回值契约无效') }
const count = (value: unknown, max = 16_000_000): value is number => Number.isSafeInteger(value) && Number(value) >= 0 && Number(value) <= max
const identifier = (value: unknown): value is string => typeof value === 'string' && value.length > 0 && value.length <= 4096
function pushValue(value: FormulaCustomResult, values: FormulaValue[]): FormulaCustomValueSlice {
  const start = values.length
  if (value !== null && typeof value === 'object' && value.kind === 'array') {
    if (!count(value.rows, 1_048_576) || !count(value.columns, 16_384) || value.rows < 1 || value.columns < 1
      || value.rows * value.columns !== value.values.length || values.length + value.values.length > 16_000_000) invalid()
    for (const cell of value.values) values.push(cell)
    return { kind: 'value', start, rows: value.rows, columns: value.columns, array: true }
  }
  if (values.length === 16_000_000) invalid()
  values.push(value); return { kind: 'value', start, rows: 1, columns: 1, array: false }
}
function encodeCapture(value: FormulaCustomCapture, values: FormulaValue[], depth = 0): FormulaCustomCapturePacket {
  if (value !== null && typeof value === 'object' && value.kind === 'customLambda') {
    if (depth > 64 || value.captures.length > 4096) invalid()
    return { kind: 'lambda', ...(value.externalCatalog ? { externalCatalog: value.externalCatalog } : {}),
      ...(value.externalBindings ? { externalBindings: value.externalBindings } : {}),
      ...(value.sheetId !== undefined ? { sheetId: value.sheetId } : {}), parameters: [...value.parameters], body: value.body, depth: value.depth,
      captures: value.captures.map(entry => ({ name: entry.name, value: encodeCapture(entry.value, values, depth + 1) })) }
  }
  if (value !== null && typeof value === 'object' && value.kind === 'capturedReference') return { kind: 'reference', sheetId: value.sheetId, reference: value.reference,
    ...(value.externalVersion ? { externalVersion: value.externalVersion } : {}),
    ...(value.additionalAreas ? { additionalAreas: value.additionalAreas } : {}) }
  return pushValue(value, values)
}
export async function encodeCustomCall(call: FormulaCustomCall, maxBytes: number, check: () => void, yieldWork: FormulaCodecYield): Promise<FormulaCustomCallPacket> {
  const values: FormulaValue[] = [], args = call.arguments.map(value => {
    const packet = encodeCapture(value, values); if (packet.kind === 'reference') invalid(); return packet
  })
  const state = call.state ?? [], statePositions = new Uint32Array(state.length * 7), stateSheetIds: string[] = [], sheets = new Map<string, number>()
  for (let index = 0; index < state.length; index++) {
    const entry = state[index]!, slice = pushValue(entry.value, values)
    let sheet = sheets.get(entry.address.sheetId)
    if (sheet === undefined) { sheet = stateSheetIds.length; sheets.set(entry.address.sheetId, sheet); stateSheetIds.push(entry.address.sheetId) }
    statePositions.set([sheet, entry.address.row, entry.address.column, slice.start, slice.rows, slice.columns, Number(slice.array)], index * 7)
    if (index % 1024 === 0) { await yieldWork(); check() }
  }
  const data = await encodeFormulaValues(values, maxBytes - statePositions.byteLength, check, yieldWork)
  return { functionId: call.functionId, name: call.name, callKey: call.callKey, sheetId: call.sheetId,
    ...(call.formulaCell ? { formulaCell: call.formulaCell } : {}), arguments: args, data, statePositions, stateSheetIds }
}
function readSlice(value: unknown, size: number): FormulaCustomValueSlice {
  if (!isRecord(value) || value.kind !== 'value' || !count(value.start) || !count(value.rows, 1_048_576)
    || !count(value.columns, 16_384) || value.rows < 1 || value.columns < 1 || typeof value.array !== 'boolean'
    || value.start + value.rows * value.columns > size || !value.array && (value.rows !== 1 || value.columns !== 1)) invalid()
  return { kind: 'value', start: value.start, rows: value.rows, columns: value.columns, array: value.array }
}
function readReference(value: unknown): FormulaReference {
  if (!isRecord(value) || value.kind !== 'cell' || !count(value.row, 1_048_575) || !count(value.column, 16_383)
    || typeof value.absoluteRow !== 'boolean' || typeof value.absoluteColumn !== 'boolean'
    || value.sheetName !== undefined && !identifier(value.sheetName)) invalid()
  return { kind: 'cell', row: value.row, column: value.column, absoluteRow: value.absoluteRow, absoluteColumn: value.absoluteColumn,
    ...(value.sheetName ? { sheetName: value.sheetName } : {}) }
}
function readRange(value: unknown): FormulaRangeReference {
  if (!isRecord(value) || value.kind !== 'range' || value.sheetName !== undefined && !identifier(value.sheetName)) invalid()
  return { kind: 'range', start: readReference(value.start), end: readReference(value.end), ...(value.sheetName ? { sheetName: value.sheetName } : {}) }
}
async function validateAst(root: unknown, check: () => void, yieldWork: FormulaCodecYield): Promise<FormulaNode> {
  const stack = [{ node: root, depth: 0 }]; let work = 0
  while (stack.length) {
    const { node, depth } = stack.pop()!
    if (!isRecord(node) || depth > 256 || ++work > 100_000) invalid()
    if (node.externalDeclarationSlot !== undefined && (!count(node.externalDeclarationSlot, WORKBOOK_EXTERNAL_LINK_LIMIT) || !node.externalDeclarationSlot)) invalid()
    const child = (value: unknown) => stack.push({ node: value, depth: depth + 1 })
    switch (node.kind) {
      case 'literal': if (node.value !== null && typeof node.value !== 'string' && typeof node.value !== 'boolean' && !(typeof node.value === 'number' && Number.isFinite(node.value))) invalid(); break
      case 'error': if (!identifier(node.code)) invalid(); break
      case 'reference': readReference(node.reference); break
      case 'range': readRange(node.reference); break
      case 'name':
        if (!identifier(node.name) || node.sheetName !== undefined && !identifier(node.sheetName)) invalid()
        if (node.externalLambda !== undefined && (node.externalLambda !== true || !identifier(node.sheetName)
          || !/^\[[1-9]\d{0,6}\][^\[\]\u0000-\u001f]*$/u.test(node.sheetName))) invalid()
        break
      case 'structured': if (typeof node.specifier !== 'string' || node.tableName !== undefined && !identifier(node.tableName) || node.sheetName !== undefined && !identifier(node.sheetName)) invalid(); break
      case 'unary':
        if (node.operator !== '+' && node.operator !== '-' && node.operator !== '@') invalid()
        if (node.externalIntersection !== undefined && (node.externalIntersection !== true || node.operator !== '@')) invalid()
        child(node.operand); break
      case 'spill': child(node.operand); break
      case 'binary': if (typeof node.operator !== 'string' || !['+', '-', '*', '/', '^', '&', '=', '<>', '<', '>', '<=', '>=', ':'].includes(node.operator)) invalid(); child(node.left); child(node.right); break
      case 'function': case 'invocation':
        if (!Array.isArray(node.arguments) || node.arguments.length > 255 || node.kind === 'function' && !identifier(node.name)) invalid()
        if (node.kind === 'function' && node.externalCache !== undefined && node.externalCache !== true) invalid()
        if (node.kind === 'function' && node.externalLocals !== undefined && (node.externalCache !== true || node.externalLocals !== true)) invalid()
        if (node.kind === 'function' && node.externalScope !== undefined && (node.externalCache !== true || !['INDIRECT', 'SHEET', 'SHEETS', 'LAMBDA'].includes(String(node.name))
          || !identifier(node.externalScope) || !/^\[[1-9]\d{0,6}\][^\[\]\u0000-\u001f]*$/u.test(node.externalScope))) invalid()
        if (node.kind === 'function' && node.declarationSheetId !== undefined && !identifier(node.declarationSheetId)) invalid()
        if (node.kind === 'invocation') child(node.callee)
        node.arguments.forEach(child); break
      case 'array':
        if (!Array.isArray(node.rows) || node.rows.length < 1 || node.rows.length > 1_048_576) invalid()
        for (const row of node.rows) { if (!Array.isArray(row) || row.length < 1 || row.length > 16_384) invalid(); row.forEach(child) }
        break
      default: invalid()
    }
    if (work % 256 === 0) { await yieldWork(); check() }
  }
  // Every discriminant, payload, child, bound reference and depth was checked.
  return root as FormulaNode
}
function catalogVersion(value: unknown): string {
  if (typeof value !== 'string' || !/^190[04]-[0-9a-f]{16}$/u.test(value)) invalid()
  return value
}
function readArea(area: unknown): FormulaCapturedArea {
  if (!isRecord(area) || !identifier(area.sheetId)) invalid()
  return { sheetId: area.sheetId, reference: readRange(area.reference),
    ...(area.externalVersion === undefined ? {} : { externalVersion: catalogVersion(area.externalVersion) }) }
}
async function readCapture(value: unknown, size: number, check: () => void, yieldWork: FormulaCodecYield, depth = 0): Promise<FormulaCustomCapturePacket> {
  if (!isRecord(value) || depth > 64) invalid()
  if (value.kind === 'value') return readSlice(value, size)
  if (value.kind === 'reference') {
    const extras = value.additionalAreas
    if (extras !== undefined && (!Array.isArray(extras) || extras.length > 254)) invalid()
    const additionalAreas = Array.isArray(extras) ? Array.from(extras, readArea) : undefined
    return { kind: 'reference', ...readArea(value), ...(additionalAreas ? { additionalAreas } : {}) }
  }
  if (value.sheetId !== undefined && !identifier(value.sheetId)) invalid()
  if (value.kind !== 'lambda' || !Array.isArray(value.parameters) || value.parameters.length > 253 || !value.parameters.every(identifier)
    || new Set(value.parameters).size !== value.parameters.length || !count(value.depth, 256) || !Array.isArray(value.captures) || value.captures.length > 4096) invalid()
  let externalCatalog: FormulaCustomLambdaPacket['externalCatalog']
  if (value.externalCatalog !== undefined) {
    const source = value.externalCatalog
    if (!isRecord(source) || !identifier(source.scope) || !/^\[[1-9]\d{0,6}\][^\[\]\u0000-\u001f]{0,255}$/u.test(source.scope)) invalid()
    externalCatalog = { scope: source.scope, version: catalogVersion(source.version) }
  }
  let externalBindings: FormulaCustomLambdaPacket['externalBindings']
  if (value.externalBindings !== undefined) {
    const bindings = value.externalBindings, slots = new Set<number>()
    if (!Array.isArray(bindings) || bindings.length > WORKBOOK_EXTERNAL_LINK_LIMIT) invalid()
    externalBindings = Array.from(bindings, entry => {
      if (!isRecord(entry) || !count(entry.slot, WORKBOOK_EXTERNAL_LINK_LIMIT) || !entry.slot || slots.has(entry.slot)) invalid()
      slots.add(entry.slot)
      return { slot: entry.slot, version: catalogVersion(entry.version) }
    })
  }
  const captures: FormulaCustomLambdaPacket['captures'] = [], names = new Set<string>()
  for (const entry of value.captures) {
    if (!isRecord(entry) || !identifier(entry.name) || names.has(entry.name)) invalid()
    names.add(entry.name); captures.push({ name: entry.name, value: await readCapture(entry.value, size, check, yieldWork, depth + 1) })
  }
  return { kind: 'lambda', ...(externalCatalog ? { externalCatalog } : {}), ...(externalBindings ? { externalBindings } : {}),
    ...(value.sheetId ? { sheetId: value.sheetId } : {}), parameters: value.parameters, depth: value.depth, body: await validateAst(value.body, check, yieldWork), captures }
}
function unpackSlice(slice: FormulaCustomValueSlice, values: FormulaValue[]): FormulaCustomResult {
  return slice.array ? { kind: 'array', rows: slice.rows, columns: slice.columns, values: values.slice(slice.start, slice.start + slice.rows * slice.columns) } : values[slice.start]!
}
function unpackCapture(packet: FormulaCustomValueSlice | FormulaCustomLambdaPacket, values: FormulaValue[]): FormulaCustomArgument
function unpackCapture(packet: FormulaCustomCapturePacket, values: FormulaValue[]): FormulaCustomCapture
function unpackCapture(packet: FormulaCustomCapturePacket, values: FormulaValue[]): FormulaCustomCapture {
  if (packet.kind === 'reference') return { kind: 'capturedReference', sheetId: packet.sheetId, reference: packet.reference,
    ...(packet.externalVersion ? { externalVersion: packet.externalVersion } : {}),
    ...(packet.additionalAreas ? { additionalAreas: packet.additionalAreas } : {}) }
  if (packet.kind === 'value') return unpackSlice(packet, values)
  return { kind: 'customLambda', ...(packet.externalCatalog ? { externalCatalog: packet.externalCatalog } : {}),
    ...(packet.externalBindings ? { externalBindings: packet.externalBindings } : {}),
    ...(packet.sheetId ? { sheetId: packet.sheetId } : {}), parameters: packet.parameters, body: packet.body, depth: packet.depth,
    captures: packet.captures.map(entry => ({ name: entry.name, value: unpackCapture(entry.value, values) })) }
}
export async function decodeCustomCall(value: unknown, maxBytes: number, check: () => void, yieldWork: FormulaCodecYield): Promise<FormulaCustomCall> {
  if (!isRecord(value) || !count(value.functionId) || value.functionId < 1 || !identifier(value.name) || !identifier(value.callKey) || !identifier(value.sheetId)
    || !Array.isArray(value.arguments) || value.arguments.length > 255 || !Array.isArray(value.stateSheetIds) || value.stateSheetIds.length > 65_536
    || !value.stateSheetIds.every(identifier) || new Set(value.stateSheetIds).size !== value.stateSheetIds.length
    || !(value.statePositions instanceof Uint32Array) || value.statePositions.byteOffset !== 0 || !(value.statePositions.buffer instanceof ArrayBuffer)
    || value.statePositions.byteLength !== value.statePositions.buffer.byteLength || value.statePositions.length % 7) invalid()
  const data = readFormulaValueBuffer(value.data, maxBytes - value.statePositions.byteLength); if (!data) invalid()
  const statePositions = value.statePositions
  if (formulaValueBufferViews(data).some(view => view.buffer === statePositions.buffer)) invalid()
  const values = await decodeFormulaValues(data, check, yieldWork), args: FormulaCustomArgument[] = [], state: FormulaCustomEvaluationState[] = []
  for (const input of value.arguments) {
    const packet = await readCapture(input, values.length, check, yieldWork); if (packet.kind === 'reference') invalid()
    args.push(unpackCapture(packet, values))
  }
  const seen = new Set<string>()
  for (let index = 0; index < value.statePositions.length; index += 7) {
    const sheetId = value.stateSheetIds[value.statePositions[index]!], row = value.statePositions[index + 1]!, column = value.statePositions[index + 2]!
    const flag = value.statePositions[index + 6]!
    if (!sheetId || row >= 1_048_576 || column >= 16_384 || flag > 1) invalid()
    const key = `${sheetId}!${row}:${column}`; if (seen.has(key)) invalid(); seen.add(key)
    const slice = readSlice({ kind: 'value', start: value.statePositions[index + 3], rows: value.statePositions[index + 4], columns: value.statePositions[index + 5], array: flag === 1 }, values.length)
    state.push({ address: { sheetId, row, column }, value: unpackSlice(slice, values) })
    if (index % 7168 === 0) { await yieldWork(); check() }
  }
  let formulaCell: FormulaCustomCall['formulaCell']
  if (value.formulaCell !== undefined) {
    if (!isRecord(value.formulaCell) || !count(value.formulaCell.row, 1_048_575) || !count(value.formulaCell.column, 16_383)) invalid()
    formulaCell = { row: value.formulaCell.row, column: value.formulaCell.column }
  }
  check(); return { functionId: value.functionId, name: value.name, callKey: value.callKey, sheetId: value.sheetId,
    ...(formulaCell ? { formulaCell } : {}), arguments: args, ...(state.length ? { state } : {}) }
}
export async function encodeCustomResult(result: FormulaCustomResult, maxBytes: number, check: () => void, yieldWork: FormulaCodecYield): Promise<FormulaCustomResultPacket> {
  const values: FormulaValue[] = [], value = pushValue(result, values)
  return { value, data: await encodeFormulaValues(values, maxBytes, check, yieldWork) }
}
export async function decodeCustomResult(packet: unknown, maxBytes: number, check: () => void, yieldWork: FormulaCodecYield): Promise<FormulaCustomResult> {
  if (!isRecord(packet)) invalid()
  const data = readFormulaValueBuffer(packet.data, maxBytes); if (!data) invalid()
  const value = readSlice(packet.value, data.values.length)
  if (value.start !== 0 || value.rows * value.columns !== data.values.length) invalid()
  return unpackSlice(value, await decodeFormulaValues(data, check, yieldWork))
}
