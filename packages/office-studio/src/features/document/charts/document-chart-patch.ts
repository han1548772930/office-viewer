import type { DocumentDrawingChartDTO } from '../../../domain/document-charts'
import { cloneOptionValue, mergeChartOptions } from '../../charts/chart-options'
import { convertChartType } from '../../charts/chart-type-conversion'
import { assertDocumentWatermarkJson } from '../watermark/document-watermark-model'
import { normalizeDocumentCharts } from './document-chart-model'

export type DocumentChartPatch = Partial<Omit<DocumentDrawingChartDTO, 'id' | 'revision'>>
export interface DocumentChartPatchEnvelope { patch: DocumentChartPatch; clear?: string[][] }
const forbidden = new Set(['__proto__', 'prototype', 'constructor'])
const keys = new Set(['type', 'data', 'geometry', 'placement', 'title', 'subtitle', 'theme', 'palette', 'options', 'legend', 'categoryField', 'valueFields', 'seriesToCategory', 'xAxis', 'yAxis', 'name', 'description', 'visible', 'selectable', 'metadata'])

/** Own undefined values are explicit clears in the fluent API. The command
 * envelope carries paths so persistence/Before/Worker JSON cannot erase them. */
export function encodeDocumentChartPatch(input: DocumentChartPatch): DocumentChartPatchEnvelope {
  assertDocumentWatermarkJson(input, true, 32 * 1024 * 1024)
  if (!input || typeof input !== 'object' || Array.isArray(input) || Object.keys(input).some(key => !keys.has(key))) throw new TypeError('文档图表修改字段无效。')
  const clear: string[][] = []
  const copy = (value: unknown, path: string[]): unknown => {
    if (value === undefined) { clear.push(path); return undefined }
    if (Array.isArray(value)) return value.map((item, index) => {
      if (item === undefined) throw new TypeError('图表集合不能包含未定义成员。')
      return copy(item, [...path, String(index)])
    })
    if (value && typeof value === 'object') return Object.fromEntries(Object.entries(value).flatMap(([key, item]) => {
      if (forbidden.has(key)) throw new TypeError('图表修改路径无效。')
      const next = copy(item, [...path, key]); return next === undefined ? [] : [[key, next]]
    }))
    return value
  }
  return { patch: copy(input, []) as DocumentChartPatch, ...(clear.length ? { clear } : {}) }
}

export function decodeDocumentChartPatch(envelope: DocumentChartPatchEnvelope): DocumentChartPatch {
  const encoded = encodeDocumentChartPatch(envelope.patch), patch = cloneOptionValue(encoded.patch) as DocumentChartPatch
  if (!Array.isArray(envelope.clear ?? [])) throw new TypeError('图表清除字段必须为路径列表。')
  const paths = [...(encoded.clear ?? []), ...(envelope.clear ?? [])]
  if (paths.length > 10000) throw new RangeError('图表清除字段超过预算。')
  for (const path of paths) {
    if (!Array.isArray(path) || !path.length || path.length > 64 || !keys.has(path[0]!) || path.some(key => typeof key !== 'string' || !key || forbidden.has(key))) throw new TypeError('图表清除路径无效。')
    let target: object = patch
    for (const key of path.slice(0, -1)) {
      if (!Object.hasOwn(target, key)) Object.defineProperty(target, key, { value: {}, enumerable: true, configurable: true, writable: true })
      const child: unknown = Reflect.get(target, key)
      if (!child || typeof child !== 'object' || Array.isArray(child)) throw new TypeError('图表清除路径不能越过集合或标量。')
      target = child
    }
    Object.defineProperty(target, path.at(-1)!, { value: undefined, enumerable: true, configurable: true, writable: true })
  }
  return patch
}

/** The same partial option merge and type conversion used by Sheets. The
 * normalized author stores JSON; undefined exists only during the patch. */
export function patchDocumentChart(chart: DocumentDrawingChartDTO, envelope: DocumentChartPatchEnvelope): DocumentDrawingChartDTO {
  const patch = decodeDocumentChartPatch(envelope), source = patch.type && patch.type !== chart.type ? convertChartType(chart, patch.type, patch.data ?? chart.data) : chart
  const options = Object.hasOwn(patch, 'options') ? patch.options === undefined ? undefined : mergeChartOptions(source.options, patch.options) : source.options
  return normalizeDocumentCharts([JSON.parse(JSON.stringify({ ...source, ...patch, options, revision: chart.revision + 1 }))])[0]!
}
