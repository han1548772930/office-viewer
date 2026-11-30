import { sheetAxisMaximum } from '../../domain/sheet-axis-structure'
import { OfficeServerError, type SyncMutation, type SyncPath, type SyncRecord, type SyncValue } from './office-server-protocol'
import { readSyncValue } from './sync-structural-mutations'

const authoredFields = ['value', 'display', 'dataType', 'cachedDataType', 'style', 'styleMaterialized', 'authoredStyle',
  'authoredStyleReference', 'clearedStyleProperties', 'themeStyle']
const literalFields = new Set(['id', 'row', 'col', ...authoredFields])
const rows = sheetAxisMaximum('row'), columns = sheetAxisMaximum('column')

function record(value: SyncValue | undefined): SyncRecord | undefined {
  return value && typeof value === 'object' && !Array.isArray(value) ? value : undefined
}

function readCellAddress(path: SyncPath): { row: number; column: number } | undefined {
  const [sheets, sheet, cells, address] = path
  if (sheets?.kind !== 'key' || sheets.value !== 'sheets' || sheet?.kind !== 'id'
    || cells?.kind !== 'key' || cells.value !== 'cells' || address?.kind !== 'key') return
  const match = /^(0|[1-9]\d*):(0|[1-9]\d*)$/u.exec(address.value)
  if (!match) return
  const row = Number(match[1]), column = Number(match[2])
  if (row < rows && column < columns) return { row, column }
}

interface Run { origin: string; first: number; length: number; position: number }

function axisRuns(state: SyncValue | undefined, axis: 'row' | 'column', limit: number): Run[] | undefined {
  const raw = record(state)?.[axis]
  if (raw === undefined) return [{ origin: 'original', first: 0, length: limit, position: 0 }]
  if (!Array.isArray(raw)) return
  const runs: Run[] = []
  let position = 0
  for (const value of raw) {
    const entry = record(value)
    if (!entry) return
    const { origin, first, length } = entry
    if (typeof origin !== 'string' || !origin || typeof first !== 'number' || !Number.isSafeInteger(first) || first < 0
      || typeof length !== 'number' || !Number.isSafeInteger(length) || length < 1 || first + length > limit || position + length > limit) return
    runs.push({ origin, first, length, position })
    position += length
  }
  if (position === limit) return runs
}

function axisCoordinate(before: SyncValue | undefined, after: SyncValue | undefined, axis: 'row' | 'column', coordinate: number, limit: number): number | undefined {
  const source = axisRuns(before, axis, limit)?.find(run => coordinate >= run.position && coordinate < run.position + run.length)
  if (!source) return
  const key = source.first + coordinate - source.position
  const destinations = axisRuns(after, axis, limit)?.filter(run => run.origin === source.origin && key >= run.first && key < run.first + run.length)
  if (destinations?.length === 1) return destinations[0]!.position + key - destinations[0]!.first
}

function axisState(model: SyncRecord, path: SyncPath): SyncValue | undefined {
  return readSyncValue(model, [...path.slice(0, 2), { kind: 'key', value: 'metadata' }, { kind: 'key', value: 'officeAxisIdentity' }])
}

function literal(value: SyncValue | undefined): boolean {
  if (value === undefined) return true
  const cell = record(value)
  return !!cell && Object.keys(cell).every(key => literalFields.has(key) || (key === 'formula' || key === 'hyperlink') && cell[key] === null
    || key === 'metadata' && !!record(cell[key]) && Object.keys(record(cell[key])!).length === 0)
}

function conflict(): never {
  throw new OfficeServerError('REVISION_CONFLICT', '行列结构编辑与已更改或无法定位的单元格重叠。', 409)
}

/** Match blank and populated scalar cells by stable row/column origin across
 * the two confirmed states. An authoritative collision stays recoverable. */
export function rebaseLiteralSheetCells(
  before: SyncRecord,
  after: SyncRecord,
  incoming: readonly SyncMutation[],
  equivalent: (left: unknown, right: unknown) => boolean,
): SyncMutation[] | undefined {
  const crossesAxes = incoming.some(mutation => readCellAddress(mutation.path)
    && (!readSyncValue(after, mutation.path.slice(0, 2)) || !equivalent(axisState(before, mutation.path), axisState(after, mutation.path))))
  if (!crossesAxes) return
  return incoming.map(mutation => {
    const { path } = mutation, position = readCellAddress(path), field = path[4]
    if (!position || field && (field.kind !== 'key' || !authoredFields.includes(field.value))) return conflict()
    const previousAxes = axisState(before, path), nextAxes = axisState(after, path)
    const row = axisCoordinate(previousAxes, nextAxes, 'row', position.row, rows)
    const column = axisCoordinate(previousAxes, nextAxes, 'column', position.column, columns)
    if (row === undefined || column === undefined || !record(readSyncValue(after, path.slice(0, 3)))) return conflict()
    const address = `${row}:${column}`, destination: SyncPath = [...path.slice(0, 3), { kind: 'key', value: address }]
    const oldCell = readSyncValue(before, path.slice(0, 4)), newCell = readSyncValue(after, destination)
    if (!literal(oldCell) || !literal(newCell) || (oldCell === undefined) !== (newCell === undefined)
      || !authoredFields.every(key => equivalent(record(oldCell)?.[key], record(newCell)?.[key]))) return conflict()

    const nextPath: SyncPath = [...destination, ...path.slice(4)]
    if (mutation.kind === 'set' && path.length === 4) {
      const cell = record(mutation.value)
      if (!cell || !literal(cell)) return conflict()
      return { ...mutation, path: nextPath, value: { ...cell, row, col: column, ...(Object.hasOwn(cell, 'id') ? { id: address } : {}) } }
    }
    if (mutation.kind === 'set' || mutation.kind === 'remove' || mutation.kind === 'text' && path.length > 4) return { ...mutation, path: nextPath }
    return conflict()
  })
}
