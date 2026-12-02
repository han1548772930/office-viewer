import type { ChartModel, SpreadsheetSheet } from '../domain/model.ts'
import { cloneModel } from '../domain/serialization.ts'
import { assertSheetShapeJson } from '../features/sheet-shapes/sheet-shape-model.ts'

function fingerprint(value: unknown): string {
  let hash = 0xcbf29ce484222325n
  const encoder = new TextEncoder(), numeric = new DataView(new ArrayBuffer(8))
  const bytes = (data: Uint8Array) => { for (const byte of data) hash = BigInt.asUintN(64, (hash ^ BigInt(byte)) * 0x100000001b3n) }
  const string = (text: string) => { bytes(encoder.encode('s')); const data = encoder.encode(text); numeric.setBigUint64(0, BigInt(data.byteLength), true); bytes(new Uint8Array(numeric.buffer)); bytes(data) }
  const visit = (entry: unknown, depth: number): void => {
    if (depth > 128) throw new TypeError('CHART_NATIVE_DATA_DEPTH')
    if (entry === null) bytes(encoder.encode('n'))
    else if (typeof entry === 'boolean') bytes(encoder.encode(entry ? 't' : 'f'))
    else if (typeof entry === 'number' && Number.isFinite(entry)) { bytes(encoder.encode('d')); numeric.setFloat64(0, entry === 0 ? 0 : entry, true); bytes(new Uint8Array(numeric.buffer)) }
    else if (typeof entry === 'string') string(entry)
    else if (Array.isArray(entry)) { bytes(encoder.encode('[')); for (const child of entry) visit(child, depth + 1); bytes(encoder.encode(']')) }
    else if (entry && typeof entry === 'object') { bytes(encoder.encode('{')); for (const key of Object.keys(entry).sort()) { string(key); visit(Object.getOwnPropertyDescriptor(entry, key)?.value, depth + 1) }; bytes(encoder.encode('}')) }
    else throw new TypeError('CHART_NATIVE_DATA_INVALID')
  }
  visit(value, 0)
  return hash.toString(16).padStart(16, '0')
}

/** A current native chart is a dependency source; the canonical ChartModel is
 * still the only author. The sparse data baseline detects actual cell edits
 * independently of chart revision or window/frame operations. */
export function hydrateWorkbookChartNativeSource(chart: ChartModel, raw: Record<string, unknown>, sheets: readonly SpreadsheetSheet[]): void {
  const value = raw.officeChartSource
  if (value === undefined || value === null) return
  if (typeof value !== 'object' || Array.isArray(value)) throw new TypeError('CHART_NATIVE_SOURCE_INVALID')
  const source = value as Record<string, unknown>
  // Imported records have already become canonical worksheet cells. Keep the
  // OPC/native source, without retaining another copy of that data matrix.
  const { projectedData: _projection, ...retained } = source
  assertSheetShapeJson(retained)
  if (source.version !== 1 || typeof source.nativeChartXml !== 'string' || typeof source.graphicDataXml !== 'string'
    || !source.package || typeof source.package !== 'object' || Array.isArray(source.package)) throw new TypeError('CHART_NATIVE_SOURCE_INVALID')
  const sheet = sheets.find(sheet => sheet.id === (chart.source.sheetId ?? chart.sheetId))
  if (!sheet) throw new TypeError('CHART_NATIVE_SOURCE_SHEET_MISSING')
  const { startRow, startCol, endRow, endCol } = chart.source.range, cells: Record<string, unknown> = {}
  for (const [key, cell] of Object.entries(sheet.cells)) {
    const [row, col] = key.split(':').map(Number)
    if (row === undefined || col === undefined || row < startRow || row > endRow || col < startCol || col > endCol
      || !Number.isSafeInteger(row) || !Number.isSafeInteger(col) || cell.value === null || cell.value === undefined) continue
    Object.defineProperty(cells, `${row}:${col}`, { value: cell.value, writable: true, configurable: true, enumerable: true })
  }
  const baseline = cloneModel(chart)
  delete baseline.metadata
  const hydrated = { ...cloneModel(retained), baseline, baselineDataFingerprint: fingerprint({ date1904: source.date1904 === true, sheetName: sheet.name, cells,
    hiddenRows: [...sheet.hiddenRows ?? []].sort((a, b) => a - b), hiddenColumns: [...sheet.hiddenColumns ?? []].sort((a, b) => a - b),
    rowHiddenSpans: sheet.rowHiddenSpans ?? [], columnHiddenSpans: sheet.columnHiddenSpans ?? [], filteredRows: [...sheet.autoFilter?.filteredRows ?? []].sort((a, b) => a - b) }) }
  assertSheetShapeJson(hydrated)
  chart.metadata = { ...chart.metadata, officeChartSource: hydrated }
  delete source.projectedData
}

