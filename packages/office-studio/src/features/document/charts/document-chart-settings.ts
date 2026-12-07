import type { DocumentChartData, DocumentDrawingChartDTO } from '../../../domain/document-charts'
import type { ChartConfig } from '../../charts/chart-engine'
import type { ChartSettingsDraft } from '../../charts/chart-settings-draft'
import type { ChartSettingsProjection } from '../../charts/chart-settings-data'
import { cloneChartOptions } from '../../charts/chart-options'
import { chartColumnName, cloneChartDraftConfig } from '../../charts/chart-settings-draft'
import { cloneModel } from '../../../domain/serialization'
import { projectChartRecordsAsync } from '../../charts/chart-record-projection'
import { prepareChartComputeInputs } from '../../charts/chart-input-preparation'
import { prepareChartStatisticsTask, decodeChartStatistics } from '../../charts/chart-statistics-compute'
import { OfficeComputeClient, type ComputeClientOptions } from '../../../compute/client'
import { ComputeError } from '../../../compute/errors'
import type { ChartComputePreparationContext } from '../../charts/chart-compute-lifecycle'
import type { DocumentChartPatch } from './document-chart-patch'
import { documentChartRenderInput } from './document-chart-render'
import { prepareChartWordCloudLayout } from '../../charts/chart-word-cloud-layout'
import { prepareChartRelationLayout } from '../../charts/chart-relation-layout'
import { assertChartPreparationMemory } from '../../charts/chart-compute-lifecycle'
import { estimateChartDataMemory, estimateChartDecodedMemory } from '../../charts/chart-compute-memory'
import { estimateChartTaskMemory } from '../../../compute/chart-tasks'
import type { ChartComputedStatistics } from '../../charts/chart-derived'
import { FormulaRecalculationService } from '../../formula/formula-recalculation-service'
import { createDocumentChartGridWorkbook, readDocumentChartGridWorkbook } from './document-chart-grid'

/** Only an ephemeral settings range expresses the embedded matrix dimensions.
 * It is never a worksheet or a persisted chart source. */
export function documentChartSettingsDraft(chart: DocumentDrawingChartDTO): ChartSettingsDraft {
  const range = { startRow: 0, startCol: 0, endRow: Math.max(1, chart.data.records.length), endCol: chart.data.fields.length - 1 },
    { type, title, subtitle, theme, palette, options, legend, categoryField, valueFields, seriesToCategory, xAxis, yAxis } = chart,
    config: ChartConfig = { type, title, subtitle, theme, palette, options, legend, categoryField, valueFields, seriesToCategory, xAxis, yAxis,
      position: { x: 0, y: 0 }, size: { width: chart.geometry.width, height: chart.geometry.height }, source: { range, orientation: 'columns' } }
  return { config: cloneChartDraftConfig(config), sourceText: `A1:${chartColumnName(range.endCol)}${range.endRow + 1}` }
}
export function documentChartWithSettings(chart: DocumentDrawingChartDTO, draft: ChartSettingsDraft): DocumentDrawingChartDTO {
  const { type, title, subtitle, theme, palette, options, legend, categoryField, valueFields, seriesToCategory, xAxis, yAxis } = draft.config
  const presentation = cloneModel({ type, title, subtitle, theme, palette: palette ? [...palette] : undefined, options: options ? cloneChartOptions(options) : undefined,
    legend: { visible: true, position: 'bottom' as const, ...legend }, categoryField: categoryField ?? 0, valueFields: [...valueFields ?? []],
    seriesToCategory: seriesToCategory ? cloneModel(seriesToCategory) : undefined,
    xAxis: { scaleType: 'linear' as const, ...xAxis }, yAxis: { scaleType: 'linear' as const, ...yAxis } })
  const { title: _title, subtitle: _subtitle, theme: _theme, palette: _palette, options: _options, seriesToCategory: _series, ...base } = chart
  return { ...base, ...presentation }
}
export function documentChartSettingsPreview(chart: DocumentDrawingChartDTO): ChartSettingsProjection {
  return { source: chart.data, needsPreparation: true }
}

export async function recalculateDocumentChartData(chart: DocumentDrawingChartDTO, environment: {
  userId: string; region: string; signal: AbortSignal; computeFactory?: (options?: ComputeClientOptions) => OfficeComputeClient
}): Promise<DocumentChartData> {
  if (!Object.values(chart.data.cells ?? {}).some(cell => cell.formula)) return chart.data
  const unitId = 'document-chart-formulas-' + crypto.randomUUID()
  const workbook = createDocumentChartGridWorkbook(chart.data, unitId)
  const formulas = new FormulaRecalculationService({ maxPendingTasks: 1 }, environment.computeFactory)
  try {
    const result = await formulas.recalculate(workbook, { documentId: unitId, modelRevision: 0, userId: environment.userId,
      numberFormatLocale: environment.region, signal: environment.signal, initialCalculation: 'forced' })
    environment.signal.throwIfAborted()
    return readDocumentChartGridWorkbook(chart, result.workbook, workbook.activeSheetId, environment.region).data
  } finally { formulas.dispose() }
}

/** A settings panel supplies the complete next configuration. Missing optional
 * options mean reset, which the existing patch envelope carries explicitly. */
export function documentChartReplacementPatch(before: DocumentDrawingChartDTO, next: DocumentDrawingChartDTO): DocumentChartPatch {
  const { id: _id, revision: _revision, ...patch } = cloneModel(next),
    clearMissing = (previous: object, current: object): void => {
      for (const [key, value] of Object.entries(previous)) {
        if (!Object.hasOwn(current, key)) { Object.defineProperty(current, key, { value: undefined, enumerable: true, writable: true, configurable: true }); continue }
        const candidate: unknown = Reflect.get(current, key)
        if (value && candidate && typeof value === 'object' && typeof candidate === 'object' && !Array.isArray(value) && !Array.isArray(candidate)) clearMissing(value, candidate)
      }
    }
  for (const key of ['title', 'subtitle', 'theme', 'palette', 'options', 'seriesToCategory', 'name', 'description', 'visible', 'selectable', 'metadata'] as const) if (!Object.hasOwn(patch, key)) Object.assign(patch, { [key]: undefined })
  for (const key of ['options', 'legend', 'xAxis', 'yAxis'] as const) { const old = before[key], current = patch[key]; if (old && current) clearMissing(old, current) }
  return patch
}

/** The same statistics planner, typed Worker protocol and Rust engine used by
 * Sheets, with a document-owned matrix and a bounded per-panel lifetime. */
export class DocumentChartSettingsComputer {
  private client?: OfficeComputeClient
  private generation = 0
  private disposed = false
  private readonly memoryBudgetBytes?: number;
  private readonly computeFactory?: (options: ComputeClientOptions) => OfficeComputeClient
  constructor(memoryBudgetBytes?: number, computeFactory?: (options: ComputeClientOptions) => OfficeComputeClient) {
    this.computeFactory = computeFactory

    this.memoryBudgetBytes = memoryBudgetBytes;
  }
  async prepare(chart: DocumentDrawingChartDTO, signal: AbortSignal, assertCurrent: () => void, documentId = 'document-chart-settings'): Promise<ChartSettingsProjection> {
    if (this.disposed) throw new ComputeError('COMPUTE_DISPOSED', '图表设置计算已释放。')
    const computeOptions = { maxPendingTasks: 2, memoryBudgetBytes: this.memoryBudgetBytes }
    const revision = ++this.generation, client = this.client ??= this.computeFactory?.(computeOptions) ?? new OfficeComputeClient(computeOptions),
      current = () => { if (this.disposed || revision !== this.generation) throw new ComputeError('COMPUTE_STALE_RESULT', '图表设置已变化。'); assertCurrent() }
    client.setDocumentRevision(documentId, revision)
    const context: ChartComputePreparationContext = { signal, assertCurrent: current, memoryBudgetBytes: this.memoryBudgetBytes, runChartTask: async task => {
      current()
      const result = await client.submit(task, { documentId, modelRevision: revision, ownership: 'transfer', signal, priority: 'interactive', timeoutMs: 30_000 }).promise
      current()
      if (result.output.kind !== 'chartStatistics') throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '图表设置收到其它计算结果。')
      return result.output
    } }
    const projected = await projectChartRecordsAsync(chart.data, chart, context), input = documentChartRenderInput(chart)
    let data = await prepareChartComputeInputs(projected, input, context)
    if (chart.type === 'wordCloud') data = await prepareChartWordCloudLayout(data, input, context)
    if (chart.type === 'relation') data = await prepareChartRelationLayout(data, input, context)
    const dataBytes = await estimateChartDataMemory(data, context), plan = await prepareChartStatisticsTask(data, input, context)
    let statistics: ChartComputedStatistics = { preparedData: data }
    if (plan.task) {
      assertChartPreparationMemory(dataBytes + estimateChartTaskMemory(plan.task.params).estimatedPeakBytes, context)
      const output = await context.runChartTask!(plan.task)
      assertChartPreparationMemory(dataBytes + output.values.byteLength + output.indices.byteLength + estimateChartDecodedMemory(output), context)
      statistics = await decodeChartStatistics(plan, output, context)
    }
    current()
    return { source: chart.data, data, statistics, prepared: true }
  }
  dispose(): void { this.disposed = true; this.generation++; this.client?.dispose(); this.client = undefined }
}
