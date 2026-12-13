import type { InlineRun } from '../../../domain/model'
import type { DocumentChartAtom } from '../../../domain/document-charts'
import { assertSheetShapeJson } from '../../sheet-shapes/sheet-shape-model'

export const DOCUMENT_CHART_ATOM = '\uFFFC'

export function documentChartAtom(run: Pick<InlineRun, 'id' | 'text' | 'metadata'>): DocumentChartAtom | undefined {
  const metadata = Object.getOwnPropertyDescriptor(run, 'metadata')
  if (metadata && (!metadata.enumerable || !('value' in metadata))) throw new TypeError('文档图表字符来源必须是普通数据字段。')
  const property = metadata?.value && typeof metadata.value === 'object'
    ? Object.getOwnPropertyDescriptor(metadata.value, 'chartAtom') : undefined
  if (!property) return undefined
  if (!property.enumerable || !('value' in property)) throw new TypeError('文档图表引用必须是普通数据。')
  const value = property.value
  assertSheetShapeJson(value)
  if (!value || typeof value !== 'object' || Array.isArray(value) || value.version !== 1
    || typeof value.chartId !== 'string' || !value.chartId.trim() || value.runId !== run.id || run.text !== DOCUMENT_CHART_ATOM
    || Object.keys(value).some(key => !['version', 'chartId', 'runId'].includes(key))) {
    throw new TypeError('文档图表没有匹配的真实占位字符。')
  }
  return { version: 1, chartId: value.chartId, runId: run.id }
}

export function setDocumentChartAtom(run: InlineRun, chartId: string): void {
  if (!chartId.trim() || chartId.length > 4096 || !run.id) throw new TypeError('文档图表身份无效。')
  run.text = DOCUMENT_CHART_ATOM
  run.metadata = { ...run.metadata, chartAtom: { version: 1, chartId, runId: run.id } satisfies DocumentChartAtom }
}
