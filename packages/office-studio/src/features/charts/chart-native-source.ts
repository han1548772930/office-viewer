import type { CellRange, ChartModel, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { ComputeError } from '../../compute/errors.ts'
import { parseFormula } from '../formula/formula-parser.ts'
import { bindFormulaReferences } from '../formula/formula-reference-binding.ts'
import { indexFormulaDefinedNames } from '../formula/formula-defined-names.ts'
import type { FormulaNode, FormulaReference } from '../formula/formula-types.ts'
import { readFormulaSpill, readFormulaSpillOwner } from '../formula/formula-spill.ts'
import { assertChartPreparationMemory, consumeChartPreparation, consumeChartPreparationSync, type ChartComputePreparationContext } from './chart-compute-lifecycle.ts'
import { ChartNativeFormulaSource } from './chart-native-formula-source.ts'
import { chartSourceVisibility } from './chart-visibility.ts'
import { workbookLinkQualifier } from '../../domain/sheet-external-links.ts'

type Source = Pick<ChartModel, 'sheetId' | 'source'>
export interface ChartNativeSourceRead { sheetId: string; range: CellRange }
export interface ChartNativeSourceSpan {
  offset: number
  count: number
  sheetId: string
  row: number
  column: number
  rowStep: number
  columnStep: number
}
export interface ChartNativeSourceTrace {
  helperId: string
  sourceKey: string
  /** Affine spans describe current formulas, never the import-time metadata. */
  fields: ChartNativeSourceSpan[][]
  reads: ChartNativeSourceRead[]
  estimatedBytes: number
}

export function isNativeChartDataSheet(sheet: SpreadsheetSheet): boolean {
  const marker = sheet.metadata?.officeNativeChartData
  return Boolean(marker && typeof marker === 'object' && !Array.isArray(marker) && (marker as { version?: unknown }).version === 1)
}

export function readChartNativeSourceTrace(workbook: WorkbookModel, chart: Source,
  context: ChartComputePreparationContext = {}): ChartNativeSourceTrace | undefined {
  return consumeChartPreparationSync(chartNativeSourceTraceSteps(workbook, chart, context), context)
}
export function readChartNativeSourceTraceAsync(workbook: WorkbookModel, chart: Source,
  context: ChartComputePreparationContext = {}): Promise<ChartNativeSourceTrace | undefined> {
  return consumeChartPreparation(chartNativeSourceTraceSteps(workbook, chart, context), context)
}

/** Resolve current sources through the workbook's existing compiler/evaluator.
 * Its temporary evaluation never publishes values or dependency recalculation.
 * A task retains this compact footprint for permission checks after yielding. */
export function* chartNativeSourceTraceSteps(workbook: WorkbookModel, chart: Source,
  context: ChartComputePreparationContext = {}): Generator<void, ChartNativeSourceTrace | undefined, void> {
  const helper = workbook.sheets.find(sheet => sheet.id === (chart.source.sheetId ?? chart.sheetId))
  if (!helper || !isNativeChartDataSheet(helper)) return undefined
  const range = chart.source.range, columns = chart.source.orientation === 'columns'
  const count = columns ? range.endCol - range.startCol + 1 : range.endRow - range.startRow + 1
  const samples = columns ? range.endRow - range.startRow + 1 : range.endCol - range.startCol + 1
  if (!Number.isSafeInteger(count) || !Number.isSafeInteger(samples) || count < 1 || samples < 1 || count * samples > 2_000_000) {
    throw new ComputeError('COMPUTE_MEMORY_LIMIT', '原生图表数据源的引用追踪超出预算。')
  }
  const sheets = new Map(workbook.sheets.map(sheet => [sheet.name.toLowerCase(), sheet]))
  const sheetsById = new Map(workbook.sheets.map(sheet => [sheet.id, sheet]))
  let names: ReturnType<typeof indexFormulaDefinedNames> | undefined
  const fields: ChartNativeSourceSpan[][] = [], reads: ChartNativeSourceRead[] = []
  let estimatedBytes = 256 + count * 48, work = 0
  let formulaSource: ChartNativeFormulaSource | undefined
  function* prepareFormulaSource(): Generator<void, ChartNativeFormulaSource, void> {
    if (formulaSource) return formulaSource
    // The evaluator owns only maps/memo/array results, borrowing the workbook.
    // Admit its sparse formula index once, rather than rebuilding per helper.
    let engineBytes = 4096 + workbook.sheets.length * 256
    for (const sheet of workbook.sheets) for (const key in sheet.cells) {
      if (!Object.hasOwn(sheet.cells, key)) continue
      if (sheet.cells[key]?.formula) engineBytes += 512
      if (++work % 256 === 0) { assertChartPreparationMemory(estimatedBytes + engineBytes, context); yield }
    }
    formulaSource = new ChartNativeFormulaSource(workbook, context, engineBytes, () => estimatedBytes)
    return formulaSource
  }
  const takeFormulaReads = (source: ChartNativeFormulaSource): void => {
    const currentReads = source.takeReads()
    for (const read of currentReads) reads.push(read)
    estimatedBytes += currentReads.length * 128
  }
  const append = (spans: ChartNativeSourceSpan[], origin: ChartNativeSourceSpan, offset: number): void => {
    origin.offset = offset
    const previous = spans.at(-1)
    const rowStep = previous ? origin.row - (previous.row + (previous.count - 1) * previous.rowStep) : 0
    const columnStep = previous ? origin.column - (previous.column + (previous.count - 1) * previous.columnStep) : 0
    if (previous && previous.sheetId === origin.sheetId && previous.offset + previous.count === offset
      && (previous.count === 1 ? Math.abs(rowStep) + Math.abs(columnStep) <= 1 : previous.rowStep === rowStep && previous.columnStep === columnStep)) {
      if (previous.count === 1) { previous.rowStep = rowStep; previous.columnStep = columnStep }
      previous.count++
    } else { spans.push(origin); estimatedBytes += 192 }
  }
  const resolve = (reference: FormulaReference): ChartNativeSourceSpan => {
    const sheet = reference.sheetName ? sheets.get(reference.sheetName.toLowerCase()) : helper
    if (!sheet) throw new ComputeError('COMPUTE_INVALID_INPUT', '原生图表公式引用的工作表不存在。', JSON.stringify({ code: 'chart.native-source-not-found', sheetName: reference.sheetName }))
    return { offset: 0, count: 1, sheetId: sheet.id, row: reference.row, column: reference.column, rowStep: 0, columnStep: 0 }
  }
  for (let field = 0; field < count; field++) {
    const spans: ChartNativeSourceSpan[] = []
    fields.push(spans)
    for (let offset = 0; offset < samples; offset++) {
      const row = range.startRow + (columns ? offset : field), column = range.startCol + (columns ? field : offset)
      const cell = helper.cells[`${row}:${column}`], spill = readFormulaSpillOwner(cell)
      const owner = spill?.sheetId === helper.id ? helper.cells[`${spill.row}:${spill.column}`] : undefined
      const footprint = readFormulaSpill(owner)
      if (spill && (!owner?.formula || !footprint || spill.row + spill.rowOffset !== row || spill.column + spill.columnOffset !== column
        || spill.rowOffset >= footprint.rows || spill.columnOffset >= footprint.columns)) {
        throw new ComputeError('COMPUTE_INVALID_INPUT', '原生图表溢出来源的所有者或坐标无效。', 'chart.native-source-spill-owner-invalid')
      }
      if (owner && spill) {
        const ownerRange = { startRow: spill.row, endRow: spill.row, startCol: spill.column, endCol: spill.column }
        context.assertNativeSourceRead?.(helper.id, ownerRange)
        reads.push({ sheetId: helper.id, range: ownerRange }); estimatedBytes += 128
      }
      const formula = cell?.formula ?? owner?.formula
      const address = owner && spill ? { row: spill.row, column: spill.column } : { row, column }
      if (formula) {
        if (formula.length > 32_768) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '原生图表公式超出引用追踪预算。')
        let node = parseFormula(formula)
        const nodes: FormulaNode[] = [node]
        let bind = false
        while (nodes.length) {
          const next = nodes.pop()!
          if (next.kind === 'name' || next.kind === 'structured') { bind = true; break }
          nodes.push(...children(next))
        }
        if (bind) node = bindFormulaReferences(node, workbook, helper, names ??= indexFormulaDefinedNames(workbook), address)
        const reference = forwardedReference(node)
        // Native external values are cached by this workbook. They have no
        // local row visibility/ACL; do not resolve [slot]Sheet as a real sheet.
        const externalReference = reference && workbookLinkQualifier(reference.sheetName)
        if (reference && !externalReference && !owner) {
          const origin = resolve(reference)
          const sourceSheet = sheetsById.get(origin.sheetId)!, sourceCell = sourceSheet.cells[`${origin.row}:${origin.column}`]
          const merged = sourceSheet.mergedRanges.some(range => origin.row >= range.startRow && origin.row <= range.endRow
            && origin.column >= range.startCol && origin.column <= range.endCol)
          if (sourceCell?.formula || readFormulaSpillOwner(sourceCell) || merged) {
            const source = yield* prepareFormulaSource()
            yield* source.resolve(formula, helper.id, address)
            takeFormulaReads(source)
          }
          append(spans, origin, offset)
        } else if (owner || !externalReference && requiresFormulaResolution(node)) {
          const source = yield* prepareFormulaSource()
          const resolved = yield* source.resolve(formula, helper.id, address)
          takeFormulaReads(source)
          if (resolved) {
            const sourceRow = resolved.range.startRow + (owner && spill ? spill.rowOffset : 0)
            const sourceColumn = resolved.range.startCol + (owner && spill ? spill.columnOffset : 0)
            if (owner && (sourceRow > resolved.range.endRow || sourceColumn > resolved.range.endCol)) {
              throw new ComputeError('COMPUTE_STALE_RESULT', '原生图表溢出来源已改变，需要重新计算数据。', 'chart.native-source-spill-shape-changed')
            }
            if (sourceRow <= resolved.range.endRow && sourceColumn <= resolved.range.endCol) append(spans,
              { offset, count: 1, sheetId: resolved.sheetId, row: sourceRow, column: sourceColumn, rowStep: 0, columnStep: 0 }, offset)
          }
        }
      }
      if (++work % 256 === 0) { assertChartPreparationMemory(estimatedBytes + (formulaSource?.estimatedBytes ?? 0), context); yield }
    }
  }
  for (const spans of fields) for (const span of spans) {
    const row = span.row + (span.count - 1) * span.rowStep, column = span.column + (span.count - 1) * span.columnStep
    reads.push({ sheetId: span.sheetId, range: { startRow: Math.min(span.row, row), endRow: Math.max(span.row, row),
      startCol: Math.min(span.column, column), endCol: Math.max(span.column, column) } })
    estimatedBytes += 128
    if (++work % 256 === 0) { assertChartPreparationMemory(estimatedBytes + (formulaSource?.estimatedBytes ?? 0), context); yield }
  }
  assertChartPreparationMemory(estimatedBytes + (formulaSource?.estimatedBytes ?? 0), context)
  const compacted = compactReads(reads)
  for (const read of compacted) {
    context.assertNativeSourceRead?.(read.sheetId, read.range)
    if (++work % 256 === 0) yield
  }
  return { helperId: helper.id, sourceKey: JSON.stringify([chart.source.sheetId ?? chart.sheetId, chart.source.range, chart.source.orientation]),
    fields, reads: compacted, estimatedBytes }
}

function children(node: FormulaNode): FormulaNode[] {
  if (node.kind === 'function') return node.arguments
  if (node.kind === 'binary') return [node.left, node.right]
  if (node.kind === 'unary' || node.kind === 'spill') return [node.operand]
  if (node.kind === 'array') return node.rows.flat()
  if (node.kind === 'invocation') return [node.callee, ...node.arguments]
  return []
}
function requiresFormulaResolution(node: FormulaNode): boolean {
  const pending: FormulaNode[] = [node]
  while (pending.length) {
    const current = pending.pop()!
    if (current.kind === 'reference' || current.kind === 'range' || current.kind === 'function' || current.kind === 'invocation' || current.kind === 'name'
      || current.kind === 'structured' || current.kind === 'spill') return true
    pending.push(...children(current))
  }
  return false
}
function forwardedReference(node: FormulaNode): FormulaReference | undefined {
  if (node.kind === 'reference') return node.reference
  if (node.kind !== 'function' || node.name.toUpperCase() !== 'IF' || node.arguments.length !== 3) return undefined
  const [condition, empty, value] = node.arguments
  if (condition?.kind !== 'function' || condition.name.toUpperCase() !== 'ISBLANK' || condition.arguments.length !== 1
    || condition.arguments[0]?.kind !== 'reference' || value?.kind !== 'reference'
    || !(empty?.kind === 'literal' && empty.value === '' || empty?.kind === 'function' && empty.name.toUpperCase() === 'NA' && empty.arguments.length === 0)) return undefined
  const left = condition.arguments[0].reference, right = value.reference
  return left.row === right.row && left.column === right.column && left.sheetName?.toLowerCase() === right.sheetName?.toLowerCase() ? right : undefined
}
function compactReads(input: ChartNativeSourceRead[]): ChartNativeSourceRead[] {
  const unique = new Map(input.map(read => [`${read.sheetId}:${read.range.startRow}:${read.range.endRow}:${read.range.startCol}:${read.range.endCol}`, read]))
  const vertical = [...unique.values()].sort((a, b) => a.sheetId.localeCompare(b.sheetId) || a.range.startCol - b.range.startCol
    || a.range.endCol - b.range.endCol || a.range.startRow - b.range.startRow || a.range.endRow - b.range.endRow)
  const merge = (reads: ChartNativeSourceRead[], rows: boolean): ChartNativeSourceRead[] => {
    const result: ChartNativeSourceRead[] = []
    for (const read of reads) {
      const previous = result.at(-1), a = previous?.range, b = read.range
      if (previous?.sheetId === read.sheetId && a && (rows
        ? a.startCol === b.startCol && a.endCol === b.endCol && b.startRow <= a.endRow + 1
        : a.startRow === b.startRow && a.endRow === b.endRow && b.startCol <= a.endCol + 1)) {
        if (rows) a.endRow = Math.max(a.endRow, b.endRow); else a.endCol = Math.max(a.endCol, b.endCol)
      } else result.push({ sheetId: read.sheetId, range: { ...b } })
    }
    return result
  }
  return merge(merge(vertical, true).sort((a, b) => a.sheetId.localeCompare(b.sheetId) || a.range.startRow - b.range.startRow
    || a.range.endRow - b.range.endRow || a.range.startCol - b.range.startCol), false)
}

/** Runtime visibility is rebuilt from the same manual/filter/outline reasons
 * as the grid. Independent source vectors can hide different points. */
export function chartNativeSourceVisibility(workbook: WorkbookModel, trace: ChartNativeSourceTrace): (field: number, offset: number) => boolean {
  const sources = new Map(trace.reads.map(read => [read.sheetId, workbook.sheets.find(sheet => sheet.id === read.sheetId)]))
  const visibility = new Map([...sources].flatMap(([id, sheet]) => sheet ? [[id, chartSourceVisibility(workbook, sheet,
    { startRow: 0, startCol: 0, endRow: (sheet.rowCount ?? 1_048_576) - 1, endCol: (sheet.columnCount ?? 16_384) - 1 })] as const] : []))
  return (field, offset) => {
    const spans = trace.fields[field] ?? []
    let low = 0, high = spans.length
    while (low < high) { const middle = (low + high) >>> 1; if (spans[middle]!.offset <= offset) low = middle + 1; else high = middle }
    const span = spans[low - 1]
    if (!span || offset >= span.offset + span.count) return true
    const source = visibility.get(span.sheetId)
    if (!source) return false
    const point = offset - span.offset
    return source.rowVisible(span.row + point * span.rowStep) && source.columnVisible(span.column + point * span.columnStep)
  }
}
