import type { CellScalar, DocumentModel } from '../../../domain/model'
import type { DocumentChartData, DocumentDrawingChartDTO } from '../../../domain/document-charts'
import { normalizeDocumentChartData } from './document-chart-model'
import { cloneModel } from '../../../domain/serialization'

export type DocumentChartDataEditMode = 'duplicateIfShared' | 'updateShared' | 'rejectIfShared'
export interface DocumentChartResourceIds { chartId: string; dataSourceId: string }
export function documentChartResourceIds(chart: DocumentDrawingChartDTO): DocumentChartResourceIds {
  const raw = chart.metadata?.publicChartIds
  if (raw !== undefined) {
    if (!raw || typeof raw !== 'object' || Array.isArray(raw) || Object.keys(raw).some(key => key !== 'chartId' && key !== 'dataSourceId')) throw new TypeError('文档图表公开资源身份无效。')
    const { chartId, dataSourceId } = raw as Record<string, unknown>
    if (typeof chartId !== 'string' || !chartId.trim() || chartId.length > 4096 || typeof dataSourceId !== 'string' || !dataSourceId.trim() || dataSourceId.length > 4096) throw new TypeError('文档图表资源缺少稳定身份。')
    return { chartId, dataSourceId }
  }
  return { chartId: `chart-${chart.id}`, dataSourceId: `data-${chart.id}` }
}
export function withDocumentChartResourceIds(chart: DocumentDrawingChartDTO, ids: DocumentChartResourceIds): DocumentDrawingChartDTO {
  const result = { ...chart, metadata: { ...chart.metadata, publicChartIds: { ...ids } } }
  documentChartResourceIds(result)
  return result
}
export function documentChartsSharingData(model: Pick<DocumentModel, 'charts'>, chart: DocumentDrawingChartDTO): DocumentDrawingChartDTO[] {
  const id = documentChartResourceIds(chart).dataSourceId
  return (model.charts ?? []).filter(item => documentChartResourceIds(item).dataSourceId === id)
}
export function documentChartDataFromValues(values: CellScalar[][]): DocumentChartData {
  if (!Array.isArray(values) || !values.length || !Array.isArray(values[0]) || !values[0].length) throw new TypeError('图表数据需要非空字段标题行。')
  const width = values[0].length
  if (values.some(row => !Array.isArray(row) || row.length !== width)) throw new TypeError('图表数据必须为等宽矩阵。')
  return normalizeDocumentChartData({ fields: values[0].map(value => value === null ? '' : String(value)), records: values.slice(1) })
}
export function documentChartDataToValues(data: DocumentChartData): CellScalar[][] {
  const valid = normalizeDocumentChartData(data)
  return [[...valid.fields], ...valid.records.map(row => [...row])]
}

const styleKeys = ['type', 'title', 'subtitle', 'theme', 'palette', 'options', 'legend', 'categoryField', 'valueFields', 'seriesToCategory', 'xAxis', 'yAxis'] as const
function style(chart: DocumentDrawingChartDTO) { return Object.fromEntries(styleKeys.map(key => [key, chart[key]])) }
/** Called for the complete document after a scoped host has been merged. Data
 * sharing counts chart resources, so two drawings of one chart are one user.
 * The ordinary changed-author ACL pass validates every propagated owner. */
export function prepareDocumentChartResourceEdit(before: Pick<DocumentModel, 'charts'>, after: Pick<DocumentModel, 'charts'>, mode: DocumentChartDataEditMode = 'duplicateIfShared'): void {
  if (!['duplicateIfShared', 'updateShared', 'rejectIfShared'].includes(mode)) throw new TypeError('图表共享数据编辑模式无效。')
  const originals = new Map((before.charts ?? []).map(chart => [chart.id, chart])), current = after.charts ?? []
  const changes = current.filter(chart => originals.has(chart.id) && JSON.stringify(chart.data) !== JSON.stringify(originals.get(chart.id)!.data))
  const processed = new Set<string>()
  for (const chart of changes) {
    const previous = originals.get(chart.id)!, ids = documentChartResourceIds(previous), nextIds = documentChartResourceIds(chart)
    if (processed.has(ids.chartId)) continue
    processed.add(ids.chartId)
    const priorUsers = (before.charts ?? []).filter(item => documentChartResourceIds(item).dataSourceId === ids.dataSourceId), shared = new Set(priorUsers.map(item => documentChartResourceIds(item).chartId)).size > 1
    if (shared && mode === 'rejectIfShared') throw new RangeError('此图表数据源被多个图表共用。')
    const fork = shared && mode === 'duplicateIfShared' && nextIds.dataSourceId === ids.dataSourceId,
      sourceId = fork ? `data-${chart.id}-${chart.revision}` : nextIds.dataSourceId
    for (const item of current) {
      const itemIds = documentChartResourceIds(item), sameChart = itemIds.chartId === ids.chartId, sameSource = itemIds.dataSourceId === ids.dataSourceId
      if (!sameChart && !(shared && mode === 'updateShared' && sameSource)) continue
      const was = originals.get(item.id)
      if (was && changes.includes(item) && JSON.stringify(item.data) !== JSON.stringify(chart.data)) throw new RangeError('同一共享图表数据源存在互相冲突的修改。')
      item.data = cloneModel(chart.data)
      if (sameChart && sourceId !== itemIds.dataSourceId) item.metadata = { ...item.metadata, publicChartIds: { ...itemIds, dataSourceId: sourceId } }
      if (item !== chart && was) item.revision = Math.max(item.revision, was.revision + 1)
    }
  }
  const styleSources = new Map<string, DocumentDrawingChartDTO>()
  for (const chart of current) {
    const previous = originals.get(chart.id)
    if (!previous || JSON.stringify(style(chart)) === JSON.stringify(style(previous))) continue
    const id = documentChartResourceIds(chart).chartId, source = styleSources.get(id)
    if (source && JSON.stringify(style(source)) !== JSON.stringify(style(chart))) throw new RangeError('同一图表资源存在互相冲突的样式修改。')
    styleSources.set(id, chart)
  }
  for (const chart of current) {
    const source = styleSources.get(documentChartResourceIds(chart).chartId)
    if (!source || source === chart) continue
    for (const key of styleKeys) {
      const value = source[key]
      if (value === undefined) Reflect.deleteProperty(chart, key)
      else Object.assign(chart, { [key]: cloneModel(value) })
    }
    chart.revision = Math.max(chart.revision, (originals.get(chart.id)?.revision ?? chart.revision) + 1)
  }
  const dataById = new Map<string, string>(), styleById = new Map<string, string>()
  for (const chart of current) {
    const ids = documentChartResourceIds(chart), data = JSON.stringify(chart.data), config = JSON.stringify({ ...style(chart), dataSourceId: ids.dataSourceId }), knownData = dataById.get(ids.dataSourceId), knownStyle = styleById.get(ids.chartId)
    if (knownData !== undefined && knownData !== data || knownStyle !== undefined && knownStyle !== config) throw new RangeError('共享图表资源的当前作者内容不一致。')
    dataById.set(ids.dataSourceId, data); styleById.set(ids.chartId, config)
  }
}
