import type { DocumentChartData, DocumentChartDataCell, DocumentDrawingChartDTO } from '../../../domain/document-charts'
import type { CellRange, CellScalar, WorkbookModel } from '../../../domain/model'
import type { OfficeParserClient } from '../../../services/wasmAdapter'
import { assertChartPreparationCurrent, assertChartPreparationMemory, consumeChartPreparation, yieldChartPreparation, type ChartComputePreparationContext } from '../../charts/chart-compute-lifecycle'
import { chartColumnName } from '../../charts/chart-settings-draft'
import { createFormulaExpressionSession } from '../../formula/formula-engine'
import { FormulaIterationPending } from '../../formula/formula-iteration'
import { formatFormulaSheetQualifier, mapFormulaSheetQualifiers } from '../../formula/formula-reference-areas'
import { hasFormulaExternalSheetId } from '../../formula/formula-external-sources'
import { chartCaption, chartWorkbookFormula, workbookName } from './document-chart-reference-binding'
import { alignBubbleRows, bubbleReferenceGroups, type ChartReference } from './document-chart-bubble-refresh'
import type { FormulaResolvedReference } from '../../formula/formula-types'
import { formatSheetValue } from '../../sheet-workbench/sheet-number-format'
import { DOCUMENT_CHART_MAX_CELLS, DOCUMENT_CHART_MAX_ROWS, normalizeDocumentChartData } from './document-chart-model'

const record = (value: unknown): Record<string, unknown> | undefined =>
  value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : undefined

function chartReferences(chart: DocumentDrawingChartDTO): ChartReference[] {
  const source = record(chart.metadata?.officeDocumentChartSource)
  const references = source?.dataReferences
  const grouped = chart.type === 'bubble' && chart.options?.mapping?.bubble?.seriesIndex != null
  if (!Array.isArray(references) || references.length > (grouped ? 4 : 3) * chart.data.fields.length) return []
  const field = (value: unknown) => Number.isSafeInteger(value) && Number(value) >= 0 && Number(value) < chart.data.fields.length
  const identities = new Set<string>()
  for (const input of references) {
    const entry = record(input)
    if (!entry || typeof entry.formula !== 'string' || !entry.formula.trim() || entry.formula.length > 32_768 || /[\0\u0001]/u.test(entry.formula)
      || grouped && typeof entry.seriesName !== 'string'
      || !field(entry.seriesField) || !Array.isArray(entry.fields) || !entry.fields.length || !entry.fields.every(field)
      || entry.kind !== 'header' && entry.kind !== 'points' && entry.kind !== 'levels'
      || entry.kind !== 'levels' && entry.fields.length !== 1) return []
    for (const index of entry.fields) {
      const identity = (entry.kind === 'header' ? 'name:' : 'point:') + index + (grouped ? ':' + entry.seriesName : '')
      if (identities.has(identity)) return []
      identities.add(identity)
    }
  }
  return bubbleReferenceGroups(chart, references) === null ? [] : references as ChartReference[]
}

export function canRefreshDocumentChartFromWorkbook(chart: DocumentDrawingChartDTO): boolean {
  return chartReferences(chart).some(reference => reference.kind !== 'header')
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
    const formula = chartWorkbookFormula(reference.formula, fileName, workbook)
    for (;;) {
      try {
        const resolved = session.readExpressionReference(formula, active.id)
        if (footprintError !== undefined) throw footprintError
        if (resolved.kind !== 'reference' || !workbook.sheets.some(sheet => sheet.id === resolved.sheetId)
          && !hasFormulaExternalSheetId(workbook, resolved.sheetId)) {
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
  const bubbles = bubbleReferenceGroups(chart, references)
  if (bubbles) {
    spent += chart.data.records.length * 24
    assertChartPreparationMemory(spent + session.calculatedCells * 48, context)
  }
  const rowCount = bubbles ? yield* alignBubbleRows(chart, bubbles, sources.map(({ reference, resolved }) => {
    const { rows, columns } = dimensions(resolved.range)
    return { reference, length: Math.max(rows, columns) }
  })) : Math.max(0, ...sources.map(({ reference, resolved }) => {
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
  const remapped = bubbles ? new Int32Array(chart.data.records.length) : undefined
  for (const group of bubbles?.groups.values() ?? [undefined]) {
    const replaced = group?.bound ?? bound
    for (let local = 0; local < (group?.length ?? rowCount); local++) {
      const previous = group ? group.oldRows[local] : local
      if (remapped && previous !== undefined) remapped[previous] = records.length + 1
      const row = fields.map((_, field) => replaced.has(field) || previous === undefined
        ? null : chart.data.records[previous]?.[field] ?? null)
      if (group && bubbles) {
        row[bubbles.seriesIndex] = group.name
        if (group.implicitSize && previous === undefined) row[bubbles.sizeIndex] = 1
      }
      records.push(row)
      const formatted = fields.map((_, field) => replaced.has(field) || previous === undefined || chart.data.date1904 !== workbook.date1904
        ? null : chart.data.formattedRecords?.[previous]?.[field] ?? null)
      displays.push(formatted)
      hasDisplay ||= formatted.some(value => value !== null)
      if (records.length % Math.max(1, Math.floor(4096 / width)) === 0) yield
    }
  }
  const oldCells = chart.data.cells ?? {}
  for (const key in oldCells) {
    const [row, field] = key.split(':').map(Number) as [number, number]
    const dest = row && remapped ? remapped[row - 1] : row
    const group = row && bubbles ? bubbles.groups.get(chart.data.records[row - 1]?.[bubbles.seriesIndex] as string) : undefined
    if ((row === 0 || dest && dest <= rowCount) && !(row === 0 ? headers : group?.bound ?? bound).has(field)) {
      cells[dest + ':' + field] = oldCells[key]!
    }
    if (++work % 4096 === 0) yield
  }
  for (const { reference, resolved } of sources) {
    const group = bubbles?.groups.get(reference.seriesName!)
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
              const local = vertical ? row - range.startRow : column - range.startCol
              const scalar = typeof value === 'object' && value !== null ? value.code : value
              if (reference.kind === 'header') { fields[field] = scalar === null ? '' : String(scalar); return }
              if (group && local >= group.length) return
              const output = local + (group?.offset ?? 0)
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

// The selected workbook and its linked caches use the same formula session.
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

const chartContentType = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'

function nativeRelationship(kind: unknown, role: 'chart' | 'package'): boolean {
  return kind === `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${role}`
    || kind === `http://purl.oclc.org/ooxml/officeDocument/relationships/${role}`
}

/** Called only after an explicit refresh. The host authorizes the exact native target. */
export type DocumentChartLinkReader = (request: Readonly<{
  target: string; chartId: string; relationshipId: string; unitId?: string; signal?: AbortSignal
}>) => Promise<Parameters<OfficeParserClient['parse']>[0]>

export function linkedDocumentChartWorkbook(chart: DocumentDrawingChartDTO) {
  const source = record(chart.metadata?.officeDocumentChartSource), packet = record(source?.package)
  const id = source?.linkedWorkbookRelationshipId
  if (!source || !packet || typeof id !== 'string' || !id.trim() || id.length > 4096
    || source.embeddedWorkbookRelationshipId !== undefined || source.embeddedWorkbookPartName !== undefined
    || typeof source.chartPartName !== 'string' || typeof packet.ownerPart !== 'string'
    || !Array.isArray(packet.relationships) || packet.relationships.length > 2048
    || !Array.isArray(packet.parts) || packet.parts.length > 2048 || !canRefreshDocumentChartFromWorkbook(chart)) return
  const parent = chartPartKey(packet.ownerPart), owner = chartPartKey(source.chartPartName)
  if (!owner || !parent || !hasBinding(packet.relationships, parent, 'chart', owner)) return
  const parts = packet.parts.map(record).filter(p => typeof p?.partName === 'string' && chartPartKey(p.partName) === owner)
  const chartPart = parts[0]
  if (!chartPart || parts.length !== 1 || chartPart.contentType !== chartContentType
    || !Array.isArray(chartPart.relationships) || chartPart.relationships.length > 2048) return
  const candidates = chartPart.relationships.map(record).filter(p => p?.id === id)
  const edge = candidates[0]
  if (!edge || candidates.length !== 1 || edge.external !== true || !nativeRelationship(edge.kind, 'package')
    || typeof edge.target !== 'string' || edge.target.length > 4096 || !/^https:\/\/[^\s\\]+$/iu.test(edge.target)) return
  try {
    const url = new URL(edge.target)
    if (!url.hostname || url.username || url.password || url.hash) return
    return { target: edge.target, relationshipId: id, chartId: chart.id }
  } catch { return }
}

async function waitForLinkedWorkbook<T>(read: () => Promise<T>, signal?: AbortSignal): Promise<T> {
  if (!signal) return read()
  signal.throwIfAborted()
  let abort: () => void
  const cancelled = new Promise<never>((_, reject) => {
    abort = () => reject(signal.reason)
    signal.addEventListener('abort', abort, { once: true })
  })
  try { return await Promise.race([cancelled, Promise.resolve().then(() => { signal.throwIfAborted(); return read() })]) }
  finally { signal.removeEventListener('abort', abort!) }
}

export async function loadDocumentChartLinkedWorkbookData(chart: DocumentDrawingChartDTO, reader: DocumentChartLinkReader,
  createParser: () => OfficeParserClient, region: string, context: WorkbookContext = {}) {
  assertChartPreparationCurrent(context)
  const link = linkedDocumentChartWorkbook(chart)
  if (!link || typeof reader !== 'function') throw new RangeError('图表外部工作簿绑定无效。')
  const current = () => {
    assertChartPreparationCurrent(context)
    const next = linkedDocumentChartWorkbook(chart)
    if (next?.target !== link.target || next.relationshipId !== link.relationshipId || next.chartId !== link.chartId) {
      throw new Error('图表外部工作簿绑定已变化。')
    }
  }
  const file = await waitForLinkedWorkbook(() => {
    current()
    return reader(Object.freeze({ ...link, unitId: context.unitId, signal: context.signal }))
  }, context.signal)
  current()
  if (!file || !Number.isSafeInteger(file.size) || file.size <= 0 || file.size > maxWorkbookBytes
    || typeof file.arrayBuffer !== 'function') throw new RangeError('图表外部工作簿大小无效。')
  const { size, name } = file
  const data = await loadDocumentChartWorkbookData(chart, { name, size, async arrayBuffer() {
    current()
    const bytes = await waitForLinkedWorkbook(() => {
      current()
      return file.arrayBuffer()
    }, context.signal)
    current()
    if (bytes.byteLength !== size) throw new RangeError('图表外部工作簿长度已变化。')
    return bytes
  } }, createParser, region, context)
  current()
  return data
}

export function documentChartWithLinkedData(chart: DocumentDrawingChartDTO, data: DocumentChartData): DocumentDrawingChartDTO {
  const link = linkedDocumentChartWorkbook(chart)
  if (!link) throw new RangeError('图表外部工作簿绑定无效。')
  return { ...chart, data, metadata: { ...chart.metadata, officeDocumentChartSource: {
    ...record(chart.metadata?.officeDocumentChartSource),
    linkedWorkbookRefresh: { version: 1, relationshipId: link.relationshipId, target: link.target, data },
  } } }
}

// A graph without a saved relationship ID still has to describe exactly one
// matching internal edge. Only the native reader can select between aliases.
function hasBinding(relationships: unknown[], owner: string, role: 'chart' | 'package', key: string, id?: string): boolean {
  const ids = new Set<string>()
  let found = false
  for (const item of relationships) {
    const binding = record(item)
    if (!binding || typeof binding.id !== 'string' || !binding.id.trim() || binding.id.length > 4096
      || ids.has(binding.id)) return false
    ids.add(binding.id)
    if (id !== undefined && binding.id !== id) continue
    if (binding.external !== false || !nativeRelationship(binding.kind, role) || typeof binding.target !== 'string'
      || chartPartKey(binding.target, owner) !== key) continue
    if (found) return false
    found = true
  }
  return found
}

function workbookBindingMatches(source: Record<string, unknown>, packet: Record<string, unknown>, parts: unknown[], key: string): boolean {
  const id = source.embeddedWorkbookRelationshipId
  const hasOwner = packet.ownerPart !== undefined || packet.relationships !== undefined
  if (source.chartPartName === undefined && id === undefined && !hasOwner) {
    // Earliest attachment-only records cannot contain a competing chart graph.
    return parts.every(item => {
      const part = record(item)
      return part && part.contentType !== chartContentType && part.relationships === undefined
    })
  }
  if (typeof source.chartPartName !== 'string' || source.chartPartName.startsWith('/')
    || id !== undefined && typeof id !== 'string') return false
  const owner = chartPartKey(source.chartPartName)
  if (!owner) return false
  if (hasOwner) {
    if (typeof packet.ownerPart !== 'string' || packet.ownerPart.startsWith('/') || !Array.isArray(packet.relationships)
      || packet.relationships.length > 2048) return false
    const parent = chartPartKey(packet.ownerPart)
    if (!parent || !hasBinding(packet.relationships, parent, 'chart', owner)) return false
  }
  let relationships: unknown[] | undefined
  for (const item of parts) {
    const part = record(item)
    if (typeof part?.partName !== 'string' || part.partName.startsWith('/')) return false
    if (chartPartKey(part.partName) !== owner) continue
    if (relationships || part.contentType !== chartContentType || !Array.isArray(part.relationships)) return false
    relationships = part.relationships
  }
  return !!relationships && hasBinding(relationships, owner, 'package', key, id)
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
  if (!key || !workbookBindingMatches(source, packet, packet.parts, key)) return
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
  return { name, size, encoded, path, source, packet, parts: packet.parts as unknown[] }
}

export function canRefreshDocumentChartFromEmbeddedWorkbook(chart: DocumentDrawingChartDTO): boolean {
  return !!embeddedWorkbookSource(chart)
}

type SheetNames = ReadonlyMap<string, string>
type WorkbookContext = ChartComputePreparationContext & { unitId?: string; baseRevision?: number; originalSheets?: SheetNames }
// Facade callbacks retain the detached workbook. The grid replaces its model on
// each command, so its editor also holds the opening identities explicitly.
const openingSheets = new WeakMap<WorkbookModel, SheetNames>()
export function documentChartSheetNames(model: WorkbookModel): SheetNames {
  const names = new Map<string, string>(), seen = new Set<string>()
  for (const sheet of model.sheets) {
    if (!sheet.id || !sheet.name || names.has(sheet.id) || seen.has(sheet.name.toLowerCase())) {
      throw new RangeError('嵌入工作簿的工作表标识或名称冲突。')
    }
    names.set(sheet.id, sheet.name)
    seen.add(sheet.name.toLowerCase())
  }
  return names
}

/** Replay captions over the exact native text, including its original quoting.
 * A second edit may undo a rename while another operand is still renamed. */
function replayChartCaptions(owner: string, expression: string, fileName: string): string {
  const invalid = () => new RangeError('图表公式包含无法独立重定位的工作表引用。')
  if (owner.length > 32_768 || expression.length > 32_768 || /[\0\u0001]/u.test(owner + expression)) throw invalid()
  const book = workbookName(fileName)
  const collect = (formula: string, names: string[]) => mapFormulaSheetQualifiers(formula, qualifier => {
    names.push(qualifier.sheetName)
    return '\0'
  })
  const captions: string[] = [], targets: string[] = []
  if (collect(owner, captions) !== collect(expression, targets) || !captions.length || captions.length !== targets.length) throw invalid()
  const bindings = new Map<string, string>(), owners = new Map<string, string>()
  let index = 0
  return mapFormulaSheetQualifiers(owner, ({ sheetName }) => {
    const target = targets[index++]!, from = chartCaption(sheetName, book), to = chartCaption(target, book)
    if (from.prefix !== to.prefix || from.sheets.length !== to.sheets.length || from.sheets.length > 2) throw invalid()
    if (from.external || !from.sheets[0] || !to.sheets[0]) {
      if (sheetName !== target) throw invalid()
      return target
    }
    for (const [i, name] of from.sheets.entries()) {
      const other = to.sheets[i]!
      for (const endpoint of [name, other]) if (!endpoint || endpoint.length > 31
        || /[\[\]:\\/?*\p{Cc}]|^'|'$/u.test(endpoint)) throw invalid()
      const key = name.toLowerCase(), next = other.toLowerCase()
      if (bindings.has(key) && bindings.get(key) !== next || owners.has(next) && owners.get(next) !== key
        || !from.prefix && name !== other && (key === book || next === book)) throw invalid()
      bindings.set(key, next)
      owners.set(next, key)
    }
    return target
  })
}

function rebindSheetNames(chart: DocumentDrawingChartDTO, original: SheetNames | undefined,
  workbook: WorkbookModel, source: Record<string, unknown>, fileName: string) {
  const current = documentChartSheetNames(workbook)
  const ids = new Map(Array.from(original ?? current, ([id, name]) => [name.toLowerCase(), id] as const))
  const previous = record(source.embeddedWorkbookEdit)?.formulaRenames
  const inputs = chartReferences(chart)
  const live = new Set(inputs.map(reference => reference.formula))
  const native = new Map<string, string>()
  if (previous !== undefined) {
    if (!Array.isArray(previous) || !previous.length || previous.length > live.size) throw new RangeError('嵌入图表缺少原始公式。')
    const originals = new Set<string>()
    for (const input of previous) {
      const entry = record(input)
      if (typeof entry?.original !== 'string' || typeof entry.formula !== 'string') throw new RangeError('嵌入图表原始公式无效。')
      if (!live.has(entry.formula) || native.has(entry.formula) || originals.has(entry.original) || entry.original === entry.formula
        || replayChartCaptions(entry.original, entry.formula, fileName) !== entry.formula) throw new RangeError('嵌入图表原始公式冲突。')
      originals.add(entry.original)
      native.set(entry.formula, entry.original)
    }
  }
  const renamed = new Map<string, string>()
  const references = inputs.map(reference => {
    const before = reference.formula
    const candidate = mapFormulaSheetQualifiers(before, qualifier => {
      const raw = qualifier.sheetName
      const book = workbookName(fileName), caption = chartCaption(raw, book)
      if (caption.external || !caption.sheets[0] || workbookName(raw) === book) return raw
      if (caption.sheets.length > 2) throw new RangeError('图表三维引用的工作表区间无效。')
      return caption.prefix + caption.sheets.map(sheet => {
        const id = ids.get(sheet.toLowerCase())
        if (!id) return sheet
        const next = current.get(id)
        if (!next) throw new RangeError('图表引用的工作表已删除，不能自动绑定同名工作表。')
        return !original || original.get(id) === next ? sheet : next
      }).join(':')
    })
    const owner = native.get(before) ?? before
    const formula = owner === candidate ? owner : replayChartCaptions(owner, candidate, fileName)
    if (formula !== owner) renamed.set(owner, formula)
    return { ...reference, formula }
  })
  const formulaRenames = Array.from(renamed, ([original, formula]) => ({ original, formula }))
  return { references, formulaRenames }
}
type EmbeddedSource = NonNullable<ReturnType<typeof embeddedWorkbookSource>>

function embeddedFile(source: EmbeddedSource, context: WorkbookContext) {
  const { name, size, encoded } = source
  return { name, size, async arrayBuffer() {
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
  } }
}

export async function loadDocumentChartEmbeddedWorkbookData(chart: DocumentDrawingChartDTO,
  createParser: () => OfficeParserClient, region: string,
  context: ChartComputePreparationContext & { unitId?: string; baseRevision?: number } = {}): Promise<DocumentChartData> {
  assertChartPreparationCurrent(context)
  const source = embeddedWorkbookSource(chart)
  if (!source) throw new RangeError('没有可刷新的嵌入工作簿。')
  return loadDocumentChartWorkbookData(chart, embeddedFile(source, context), createParser, region, context)
}

// An edit replaces one dependency. Read-only refresh also supports older
// snapshots and macro-enabled workbooks for which that would be lossy.
function editableSource(chart: DocumentDrawingChartDTO) {
  const current = embeddedWorkbookSource(chart)
  if (!current || !/\.xlsx$/iu.test(current.name)) return
  const { packet, parts, source, path } = current
  if (typeof packet.ownerPart !== 'string' || typeof source.chartPartName !== 'string'
    || !Array.isArray(packet.relationships) || typeof source.nativeChartXml !== 'string' || !record(source.baseline)) return
  const chartKey = chartPartKey(source.chartPartName), workbookKey = chartPartKey(path)
  if (!chartKey || !workbookKey) return
  let owners = 0, packages = 0, relationshipId: string | undefined
  for (const item of [packet, ...parts]) {
    const part = record(item), owner = item === packet ? packet.ownerPart : part?.partName
    if (!part || typeof owner !== 'string' || part.relationships !== undefined && !Array.isArray(part.relationships)) return
    if (part.partName === path && Array.isArray(part.relationships) && part.relationships.length) return
    const chartOwner = item !== packet && chartPartKey(owner) === chartKey
    for (const input of (part.relationships ?? []) as unknown[]) {
      const relation = record(input)
      if (!relation || typeof relation.target !== 'string') return
      const packageEdge = chartOwner && nativeRelationship(relation.kind, 'package')
      if (packageEdge) packages++
      if (relation.external === true) continue
      const target = chartPartKey(relation.target, owner)
      if (!target) return
      if (target !== workbookKey) continue
      owners++
      if (packageEdge && relation.external === false && typeof relation.id === 'string') relationshipId = relation.id
    }
  }
  if (owners !== 1 || !relationshipId) return
  // Legacy imports may omit the ID. Only promote an exclusive, unambiguous
  // package edge. The writer also checks the native externalData owner.
  if (source.embeddedWorkbookRelationshipId === undefined ? packages !== 1
    : source.embeddedWorkbookRelationshipId !== relationshipId) return
  return { ...current, relationshipId }

}

export function canEditDocumentChartEmbeddedWorkbook(chart: DocumentDrawingChartDTO): boolean {
  return !!editableSource(chart)
}

export async function openDocumentChartEmbeddedWorkbook(chart: DocumentDrawingChartDTO,
  createParser: () => OfficeParserClient, context: WorkbookContext = {}): Promise<WorkbookModel> {
  assertChartPreparationCurrent(context)
  const source = editableSource(chart)
  if (!source) throw new RangeError('嵌入工作簿缺少独立的 XLSX 绑定。')
  const parser = createParser()
  try {
    const parsed = await parser.parse(embeddedFile(source, context), { signal: context.signal, unitId: context.unitId,
      baseRevision: context.baseRevision, isCurrent: () => {
        try { assertChartPreparationCurrent(context); return true } catch { return false }
      } })
    assertChartPreparationCurrent(context)
    if (parsed.kind !== 'workbook' || !parsed.model.sheets.length) throw new TypeError('嵌入图表数据不是可编辑工作簿。')
    openingSheets.set(parsed.model, documentChartSheetNames(parsed.model))
    return parsed.model
  } finally { parser.dispose() }
}

/** Return one detached chart draft. The caller owns the single Docs transaction. */
export async function applyDocumentChartEmbeddedWorkbook(chart: DocumentDrawingChartDTO, workbook: WorkbookModel,
  createParser: () => OfficeParserClient, createWriter: () => import('../../../services/exportService').OfficeWriterClient,
  region: string, context: WorkbookContext = {}): Promise<DocumentDrawingChartDTO> {
  assertChartPreparationCurrent(context)
  const current = editableSource(chart)
  if (!current) throw new RangeError('嵌入工作簿绑定已变化。')
  const { path, name, source, packet, parts } = current
  const { references, formulaRenames } = rebindSheetNames(chart, context.originalSheets ?? openingSheets.get(workbook), workbook, source, name)
  const rebound = { ...chart, metadata: { ...chart.metadata, officeDocumentChartSource: { ...source, dataReferences: references } } }
  const writer = createWriter()
  try {
    const { bytes, warnings } = await writer.exportModel('workbook', workbook, { format: 'xlsx', signal: context.signal,
      modelRevision: context.baseRevision, isCurrent: () => {
        try { assertChartPreparationCurrent(context); return true } catch { return false }
      } })
    assertChartPreparationCurrent(context)
    if (warnings.length) throw new Error(warnings[0]!.message)
    if (!bytes.length || bytes.length > maxWorkbookBytes) throw new RangeError('嵌入工作簿超出写入预算。')
    assertChartPreparationMemory(bytes.length * 8, context)
    // Read back the actual export, including formula caches and number formats.
    const data = await loadDocumentChartWorkbookData(rebound, { name, size: bytes.length,
      async arrayBuffer() { return new Uint8Array(bytes).buffer } }, createParser, region, context)
    const chunks: string[] = [], step = 3 * 8192
    for (let start = 0; start < bytes.length; start += step) {
      if (start && start % (step * 8) === 0) await yieldChartPreparation(context)
      chunks.push(btoa(String.fromCharCode(...bytes.subarray(start, start + step))))
    }
    assertChartPreparationCurrent(context)
    const latest = editableSource(chart)
    if (!latest || latest.encoded !== current.encoded || latest.path !== path || latest.relationshipId !== current.relationshipId
      || latest.packet !== packet || latest.parts !== parts) throw new RangeError('嵌入工作簿版本已变化。')
    const updated = parts.map(part => record(part)?.partName === path ? { ...record(part), dataBase64: chunks.join('') } : part)
    return { ...chart, data, metadata: { ...chart.metadata, officeDocumentChartSource: { ...source,
      embeddedWorkbookRelationshipId: current.relationshipId, dataReferences: references, package: { ...packet, parts: updated },
      embeddedWorkbookEdit: { version: 1, partName: path, data, ...(formulaRenames.length ? { formulaRenames } : {}) } } } }
  } finally { writer.dispose() }
}
