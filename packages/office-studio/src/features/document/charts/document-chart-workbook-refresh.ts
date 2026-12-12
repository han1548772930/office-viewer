import type { DocumentChartData, DocumentChartDataCell, DocumentDrawingChartDTO } from '../../../domain/document-charts'
import type { CellRange, CellScalar, WorkbookModel } from '../../../domain/model'
import type { OfficeParserClient } from '../../../services/wasmAdapter'
import { assertChartPreparationCurrent, assertChartPreparationMemory, consumeChartPreparation, yieldChartPreparation, type ChartComputePreparationContext } from '../../charts/chart-compute-lifecycle'
import { chartColumnName } from '../../charts/chart-settings-draft'
import { createFormulaExpressionSession } from '../../formula/formula-engine'
import { FormulaIterationPending } from '../../formula/formula-iteration'
import { formatFormulaSheetQualifier, mapFormulaSheetQualifiers, readFormulaSheetQualifier } from '../../formula/formula-reference-areas'
import type { FormulaResolvedReference } from '../../formula/formula-types'
import { formatSheetValue } from '../../sheet-workbench/sheet-number-format'
import { DOCUMENT_CHART_MAX_CELLS, DOCUMENT_CHART_MAX_ROWS, normalizeDocumentChartData } from './document-chart-model'

interface ChartReference {
  formula: string
  fields: number[]
  seriesField: number
  kind: 'header' | 'points' | 'levels'
}

const record = (value: unknown): Record<string, unknown> | undefined =>
  value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : undefined

function chartReferences(chart: DocumentDrawingChartDTO): ChartReference[] {
  const source = record(chart.metadata?.officeDocumentChartSource)
  const references = source?.dataReferences
  if (!Array.isArray(references) || references.length > 3 * chart.data.fields.length) return []
  const field = (value: unknown) => Number.isSafeInteger(value) && Number(value) >= 0 && Number(value) < chart.data.fields.length
  const identities = new Set<string>()
  for (const input of references) {
    const entry = record(input)
    if (!entry || typeof entry.formula !== 'string' || !entry.formula.trim() || entry.formula.length > 32_768
      || !field(entry.seriesField) || !Array.isArray(entry.fields) || !entry.fields.length || !entry.fields.every(field)
      || entry.kind !== 'header' && entry.kind !== 'points' && entry.kind !== 'levels'
      || entry.kind !== 'levels' && entry.fields.length !== 1) return []
    for (const index of entry.fields) {
      const identity = (entry.kind === 'header' ? 'name:' : 'point:') + index
      if (identities.has(identity)) return []
      identities.add(identity)
    }
  }
  return references as ChartReference[]
}

export function canRefreshDocumentChartFromWorkbook(chart: DocumentDrawingChartDTO): boolean {
  return chartReferences(chart).some(reference => reference.kind !== 'header')
}

function workbookName(value: string): string {
  return value.split(/[\\/]/u).at(-1)!.toLowerCase()
}

/** Chart formulas may name the selected file rather than an XLSX link slot. */
function chartWorkbookFormula(input: string, fileName: string): string {
  let formula = input.trim().replace(/^=/u, '').trimStart()
  const owner = readFormulaSheetQualifier(formula, 0)
  const source = workbookName(fileName)
  if (owner && !owner.external && workbookName(owner.sheetName) === source) formula = formula.slice(owner.end)
  if (owner?.external && /^\[[^\]]+\]$/u.test(owner.sheetName)
    && workbookName(owner.sheetName.slice(1, -1)) === source) formula = formula.slice(owner.end)
  return '=' + mapFormulaSheetQualifiers(formula, qualifier => {
    if (!qualifier.external) return qualifier.sheetName
    const link = /^(?:[^[]*[\\/])?\[([^\]]+)\](.+)$/u.exec(qualifier.sheetName)
    return link && workbookName(link[1]!) === source ? link[2]! : null
  })
}

function dimensions(range: CellRange) {
  return { rows: range.endRow - range.startRow + 1, columns: range.endCol - range.startCol + 1 }
}

interface ReferenceSource {
  reference: ChartReference
  resolved: FormulaResolvedReference
}

function* refreshChartSteps(chart: DocumentDrawingChartDTO, workbook: WorkbookModel, fileName: string, region: string,
  context: ChartComputePreparationContext): Generator<void, DocumentChartData, void> {
  const references = chartReferences(chart)
  const active = workbook.sheets.find(sheet => sheet.id === workbook.activeSheetId) ?? workbook.sheets[0]
  if (!active || !references.some(reference => reference.kind !== 'header')) throw new RangeError('该图表缺少可刷新的工作簿引用。')
  let spent = 4096 + workbook.sheets.length * 256, work = 0, footprintError: unknown
  for (const sheet of workbook.sheets) for (const key in sheet.cells) {
    if (sheet.cells[key]?.formula) spent += 512
    if (++work % 4096 === 0) { assertChartPreparationMemory(spent, context); yield }
  }
  const session = createFormulaExpressionSession(workbook, { maxCalculatedCells: DOCUMENT_CHART_MAX_CELLS,
    canReadRange(sheet, range) {
      try { context.assertNativeSourceRead?.(sheet.id, range); return true }
      catch (reason) { footprintError = reason; return false }
    } })
  const sources: ReferenceSource[] = []
  const lengths = new Map<number, number>(), horizontal = new Set<number>()
  for (const reference of references) {
    const formula = chartWorkbookFormula(reference.formula, fileName)
    for (;;) {
      try {
        const resolved = session.readExpressionReference(formula, active.id)
        if (footprintError !== undefined) throw footprintError
        if (resolved.kind !== 'reference' || !workbook.sheets.some(sheet => sheet.id === resolved.sheetId)) {
          throw new RangeError('所选工作簿无法解析原生图表引用。')
        }
        const { rows, columns } = dimensions(resolved.range)
        if (rows * columns > DOCUMENT_CHART_MAX_CELLS || reference.kind !== 'levels' && rows > 1 && columns > 1
          || reference.kind === 'header' && rows * columns !== 1) throw new RangeError('图表引用的工作簿区域尺寸无效。')
        if (reference.kind === 'points' && reference.fields[0] === reference.seriesField) {
          lengths.set(reference.seriesField, Math.max(rows, columns))
          if (rows === 1 && columns > 1) horizontal.add(reference.seriesField)
        }
        sources.push({ reference, resolved })
        break
      } catch (error) {
        if (!(error instanceof FormulaIterationPending)) throw error
        yield
      }
    }
    assertChartPreparationMemory(spent + session.calculatedCells * 48, context)
    yield
  }
  const rowCount = Math.max(0, ...sources.map(({ reference, resolved }) => {
    const { rows, columns } = dimensions(resolved.range)
    if (reference.kind === 'header') return 0
    if (reference.kind === 'points') return Math.max(rows, columns)
    const levels = reference.fields.length
    const vertical = columns === levels, alongRows = rows === levels
    const length = lengths.get(reference.seriesField)
    if (vertical && (!alongRows || length === rows && !horizontal.has(reference.seriesField))) return rows
    if (alongRows) return columns
    throw new RangeError('多级图表分类的区域与原生字段数量不匹配。')
  }), ...chart.valueFields.filter(field => !lengths.has(field)).map(() => chart.data.records.length))
  const width = chart.data.fields.length
  if (rowCount > DOCUMENT_CHART_MAX_ROWS || rowCount * width > DOCUMENT_CHART_MAX_CELLS) throw new RangeError('刷新的图表数据超出允许的单元格范围。')
  spent += rowCount * (width * 24 + 96)
  assertChartPreparationMemory(spent + session.calculatedCells * 48, context)

  const fields = [...chart.data.fields]
  const bound = new Set(sources.filter(source => source.reference.kind !== 'header').flatMap(source => source.reference.fields))
  const headers = new Set(sources.filter(source => source.reference.kind === 'header').flatMap(source => source.reference.fields))
  const records: CellScalar[][] = [], displays: Array<Array<string | null>> = []
  const cells: Record<string, DocumentChartDataCell> = {}
  let hasDisplay = false
  for (let row = 0; row < rowCount; row++) {
    records.push(fields.map((_, field) => bound.has(field) ? null : chart.data.records[row]?.[field] ?? null))
    const formatted = fields.map((_, field) => bound.has(field) || chart.data.date1904 !== workbook.date1904
      ? null : chart.data.formattedRecords?.[row]?.[field] ?? null)
    displays.push(formatted)
    hasDisplay ||= formatted.some(value => value !== null)
    if ((row + 1) % Math.max(1, Math.floor(4096 / width)) === 0) yield
  }
  for (const [key, cell] of Object.entries(chart.data.cells ?? {})) {
    const [row, field] = key.split(':').map(Number) as [number, number]
    if (row <= rowCount && !(row === 0 ? headers : bound).has(field)) cells[key] = cell
  }
  for (const { reference, resolved } of sources) {
    const { range } = resolved
    const { rows, columns } = dimensions(range)
    const levels = reference.fields.length
    const vertical = reference.kind === 'levels'
      ? columns === levels && (rows !== levels || lengths.get(reference.seriesField) === rows && !horizontal.has(reference.seriesField))
      : columns === 1
    const columnsPerChunk = Math.min(columns, 4096), rowsPerChunk = Math.max(1, Math.floor(4096 / columnsPerChunk))
    const source = formatFormulaSheetQualifier(resolved.sheetName)
    for (let startRow = range.startRow; startRow <= range.endRow; startRow += rowsPerChunk) {
      const endRow = Math.min(startRow + rowsPerChunk - 1, range.endRow)
      for (let startCol = range.startCol; startCol <= range.endCol; startCol += columnsPerChunk) {
        const endCol = Math.min(startCol + columnsPerChunk - 1, range.endCol)
        const area = '=' + source + chartColumnName(startCol) + (startRow + 1) + ':' + chartColumnName(endCol) + (endRow + 1)
        for (;;) {
          try {
            const read = session.readExpressionReference(area, active.id, (sheet, row, column, value) => {
              if (!sheet || sheet.id !== resolved.sheetId) throw new RangeError('图表来源引用在求值期间已改变。')
              const field = reference.fields[reference.kind === 'levels'
                ? vertical ? column - range.startCol : row - range.startRow : 0]!
              const output = vertical ? row - range.startRow : column - range.startCol
              const scalar = typeof value === 'object' && value !== null ? value.code : value
              if (reference.kind === 'header') { fields[field] = scalar === null ? '' : String(scalar); return }
              records[output]![field] = scalar
              spent += typeof scalar === 'string' ? scalar.length * 2 : 0
              const pattern = sheet.cells[`${row}:${column}`]?.style.numberFormat
              if (!pattern || /^general$/iu.test(pattern)) return
              const display = formatSheetValue(scalar, pattern, workbook.date1904, region) ?? null
              displays[output]![field] = display
              hasDisplay ||= display !== null
              cells[`${output + 1}:${field}`] = { numberFormat: pattern }
              spent += 96 + pattern.length * 2 + (display?.length ?? 0) * 2
            })
            if (footprintError !== undefined) throw footprintError
            if (read.kind !== 'reference' || read.sheetId !== resolved.sheetId || read.range.startRow !== startRow
              || read.range.endRow !== endRow || read.range.startCol !== startCol || read.range.endCol !== endCol) {
              throw new RangeError('图表来源引用在求值期间已改变。')
            }
            break
          } catch (error) {
            if (!(error instanceof FormulaIterationPending)) throw error
            yield
          }
        }
        assertChartPreparationMemory(spent + session.calculatedCells * 48, context)
        yield
      }
    }
  }
  return normalizeDocumentChartData({ fields, records, date1904: workbook.date1904,
    ...(hasDisplay ? { formattedRecords: displays } : {}), ...(Object.keys(cells).length ? { cells } : {}) })
}

// ONLYOFFICE web-apps f79972a4 apps/documenteditor/main/app/view/ChartSettings.js
// onUpdateData routes to data:updatereferences. The selected local workbook is
// resolved through the ordinary formula session before the host chart command.
export function refreshDocumentChartFromWorkbook(chart: DocumentDrawingChartDTO, workbook: WorkbookModel,
  fileName: string, region: string, context: ChartComputePreparationContext = {}): Promise<DocumentChartData> {
  return consumeChartPreparation(refreshChartSteps(chart, workbook, fileName, region, context), context)
}

export async function loadDocumentChartWorkbookData(chart: DocumentDrawingChartDTO,
  file: Parameters<OfficeParserClient['parse']>[0], createParser: () => OfficeParserClient, region: string,
  context: ChartComputePreparationContext & { unitId?: string; baseRevision?: number }): Promise<DocumentChartData> {
  if (!canRefreshDocumentChartFromWorkbook(chart)) throw new RangeError('该图表缺少可刷新的工作簿引用。')
  context.signal?.throwIfAborted()
  context.assertCurrent?.()
  const parser = createParser()
  try {
    const source = await parser.parse(file, { signal: context.signal, unitId: context.unitId, baseRevision: context.baseRevision,
      isCurrent: () => {
        try { context.assertCurrent?.(); return !context.signal?.aborted }
        catch { return false }
      } })
    if (source.kind !== 'workbook') throw new TypeError('图表数据来源必须是工作簿。')
    return await refreshDocumentChartFromWorkbook(chart, source.model, source.fileName, region, context)
  } finally {
    parser.dispose()
  }
}


// Matches the DOCX drawing dependency budget in document_drawing_package.rs.
const maxWorkbookBytes = 16 * 1024 * 1024
// Use the relationship selected by the native reader. Never search the part list
// for the first workbook, as older attachments can coexist in the same graph.
function chartPartKey(target: string, owner?: string): string | undefined {
  if (!target || target.length > (owner ? 2048 : 1024) || target.startsWith('//') || /[\\:?#]/u.test(target)) return
  const segments = owner && !target.startsWith('/') ? owner.split('/').slice(0, -1) : []
  try {
    for (const segment of target.replace(/^\//u, '').split('/')) {
      if (owner && segment === '.') continue
      if (owner && segment === '..') {
        if (!segments.pop()) return
        continue
      }
      const value = decodeURIComponent(segment)
      if (!value || value.endsWith('.') || /[\p{Cc}/\\]/u.test(value)) return
      segments.push(encodeURIComponent(value))
    }
  } catch { return }
  const canonical = segments.join('/')
  return canonical && canonical.length <= 1024 ? canonical.toLowerCase() : undefined
}

function workbookBindingMatches(source: Record<string, unknown>, parts: unknown[], key: string): boolean {
  const id = source.embeddedWorkbookRelationshipId
  if (id === undefined) return true // pre-binding snapshots retain part-name lookup
  if (typeof id !== 'string' || !id.trim() || id.length > 4096 || typeof source.chartPartName !== 'string') return false
  const owner = chartPartKey(source.chartPartName)
  if (!owner) return false
  let relationships: unknown[] | undefined
  for (const item of parts) {
    const part = record(item)
    if (typeof part?.partName !== 'string' || chartPartKey(part.partName) !== owner) continue
    if (relationships || part.contentType !== 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
      || !Array.isArray(part.relationships)) return false
    relationships = part.relationships
  }
  let found = false
  for (const item of relationships ?? []) {
    const binding = record(item)
    if (binding?.id !== id) continue
    if (found || binding.external !== false || typeof binding.target !== 'string'
      || binding.kind !== 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package'
        && binding.kind !== 'http://purl.oclc.org/ooxml/officeDocument/relationships/package'
      || chartPartKey(binding.target, owner) !== key) return false
    found = true
  }
  return found
}

function embeddedWorkbookSource(chart: DocumentDrawingChartDTO) {
  const source = record(chart.metadata?.officeDocumentChartSource)
  const packet = record(source?.package), path = source?.embeddedWorkbookPartName
  if (source?.version !== 1 || packet?.version !== 1 || typeof path !== 'string' || /[\\:?#]/u.test(path)
    || path.replace(/^\//u, '').split('/').some(segment => !segment || segment === '.' || segment === '..')
    || !Array.isArray(packet.parts) || packet.parts.length > 2048) return
  const name = path.split('/').at(-1)!
  const type = /\.xlsx$/iu.test(name) ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    : /\.xlsm$/iu.test(name) ? 'application/vnd.ms-excel.sheet.macroenabled.12' : undefined
  if (!type || !canRefreshDocumentChartFromWorkbook(chart)) return
  let encoded: string | undefined
  const key = chartPartKey(path)
  if (!key || !workbookBindingMatches(source, packet.parts, key)) return
  for (const entry of packet.parts) {
    const part = record(entry)
    if (typeof part?.partName !== 'string' || chartPartKey(part.partName) !== key) continue
    if (encoded !== undefined || part.partName !== path || typeof part.contentType !== 'string'
      || part.contentType.toLowerCase() !== type || typeof part.dataBase64 !== 'string') return
    encoded = part.dataBase64
  }
  if (!encoded || encoded.length % 4 || encoded.length > Math.ceil(maxWorkbookBytes / 3) * 4) return
  const size = encoded.length / 4 * 3 - (encoded.endsWith('==') ? 2 : encoded.endsWith('=') ? 1 : 0)
  if (size > maxWorkbookBytes) return
  return { name, size, encoded }
}

export function canRefreshDocumentChartFromEmbeddedWorkbook(chart: DocumentDrawingChartDTO): boolean {
  return !!embeddedWorkbookSource(chart)
}

export async function loadDocumentChartEmbeddedWorkbookData(chart: DocumentDrawingChartDTO,
  createParser: () => OfficeParserClient, region: string,
  context: ChartComputePreparationContext & { unitId?: string; baseRevision?: number } = {}): Promise<DocumentChartData> {
  assertChartPreparationCurrent(context)
  const source = embeddedWorkbookSource(chart)
  if (!source) throw new RangeError('没有可刷新的嵌入工作簿。')
  const { name, size, encoded } = source
  return loadDocumentChartWorkbookData(chart, { name, size, async arrayBuffer() {
    assertChartPreparationCurrent(context)
    const step = 256 * 1024
    assertChartPreparationMemory(size + Math.min(step, encoded.length) * 4, context)
    const bytes = new Uint8Array(size)
    let offset = 0
    for (let start = 0; start < encoded.length; start += step) {
      if (start) await yieldChartPreparation(context)
      const block = encoded.slice(start, start + step)
      if (start + step < encoded.length && block.includes('=')) throw new TypeError('嵌入工作簿编码无效。')
      const decoded = atob(block)
      if (btoa(decoded) !== block) throw new TypeError('嵌入工作簿编码无效。')
      for (let i = 0; i < decoded.length; i++) bytes[offset++] = decoded.charCodeAt(i)
    }
    if (offset !== size) throw new TypeError('嵌入工作簿长度无效。')
    assertChartPreparationCurrent(context)
    return bytes.buffer
  } }, createParser, region, context)
}
