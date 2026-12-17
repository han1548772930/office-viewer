import { DocDrawingKind, DocHostKind, DocNoteKind, DocWrapStyle } from '../domain/document-kinds'
import type { DocumentModel } from '../domain/model'
import type { DocumentDrawingChartDTO } from '../domain/document-charts'
import type { DocumentDrawingHost } from '../domain/document-shapes'
import { cloneModel } from '../domain/serialization'
import { drawingAffineFrame, drawingAffineFromFrame } from '../domain/drawing-affine'
import { documentStoredBlockHosts } from '../features/document/model/document-block-host'
import { visitDocumentBlocks } from '../features/document/model/document-structural-blocks'
import { documentChartAtom, documentChartPlaceholderIndex, normalizeDocumentCharts, setDocumentChartAtom } from '../features/document/charts/document-chart-model'
import { documentChartResourceIds, prepareDocumentChartResourceEdit } from '../features/document/charts/document-chart-resources'
import { assertDocumentWatermarkJson } from '../features/document/watermark/document-watermark-model'
import { drawingDescendants, indexDrawingState, readDrawingState } from '../features/drawing-groups/drawing-group-model'
import { documentPublicBodyIndex } from './document-public-body'
import { documentSegmentIdForHost } from './document-segments'
import { bodyRecord, type UniverBodyRecord } from './document-body-style'
import { DOCUMENT_BODY_TOKENS } from './document-body-types'
import { documentImageFromDrawing } from './document-image-body'
import { documentChartDataFromPublic, documentChartPresentationFromPublic, documentChartPublicDataSource, documentChartPublicResource } from './document-chart-public-config'

export const DOCUMENT_CHART_PLUGIN = 'DOC_CHART_PLUGIN'
const compact = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T
function canonical(value: unknown): string {
  if (Array.isArray(value)) return '[' + value.map(canonical).join(',') + ']'
  if (value && typeof value === 'object') return '{' + Object.keys(value).filter(key => Reflect.get(value, key) !== undefined).sort().map(key => JSON.stringify(key) + ':' + canonical(Reflect.get(value, key))).join(',') + '}'
  return JSON.stringify(value)
}
function bodyForHost(snapshot: UniverBodyRecord, model: DocumentModel, host?: DocumentDrawingHost): UniverBodyRecord | undefined {
  if (!host) return snapshot
  const segment = documentSegmentIdForHost(model, host)
  const collections = host.kind === DocHostKind.Story ? [host.story.toLowerCase().includes('header') ? 'headers' : 'footers']
    : host.kind === DocHostKind.Note ? [host.noteKind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes', 'notes'] : [host.noteKind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes']
  for (const key of collections) { const value = bodyRecord(snapshot[key])[segment]; if (value && typeof value === 'object' && !Array.isArray(value)) return value as UniverBodyRecord }
  return undefined
}
function publicDrawing(chart: DocumentDrawingChartDTO): UniverBodyRecord {
  const frame = drawingAffineFrame(chart.geometry), placement = chart.placement, layout = { inline: 0, behindText: 1, inFrontOfText: 1, wrapSquare: 3, wrapTopAndBottom: 6 }
  return compact({ drawingId: chart.id, drawingType: 2, chartId: documentChartResourceIds(chart).chartId, name: chart.name, title: chart.name ?? '', description: chart.description ?? '',
    hidden: chart.visible === false, selectable: chart.selectable !== false, behindDoc: Number(placement.wrappingStyle === DocWrapStyle.BehindText), layoutType: layout[placement.wrappingStyle],
    wrapText: ['both', 'left', 'right', 'largest'].indexOf(placement.wrapSide ?? 'both'), distT: placement.distances?.top ?? 0, distR: placement.distances?.right ?? 0, distB: placement.distances?.bottom ?? 0, distL: placement.distances?.left ?? 0,
    allowOverlap: placement.allowOverlap ?? true, layoutInCell: placement.layoutInCell ?? true, locked: placement.lockAnchor ?? false,
    docTransform: { size: { width: frame.width, height: frame.height }, angle: Math.atan2(chart.geometry.matrix.b, chart.geometry.matrix.a) * 180 / Math.PI,
      ...(placement.wrappingStyle === DocWrapStyle.Inline ? {} : { positionH: placement.positionH ?? { relativeFrom: 0, posOffset: 0 }, positionV: placement.positionV ?? { relativeFrom: 1, posOffset: 0 } }) } })
}
function projection(resource: UniverBodyRecord, source: UniverBodyRecord, drawing: UniverBodyRecord, paragraphId: string, runId: string, host: DocumentDrawingHost | undefined, order: number): string {
  const { officeStudioChart: _extension, ...fixed } = drawing
  return canonical({ resource, source, drawing: fixed, paragraphId, runId, host: host ?? null, order })
}
function pluginResource(snapshot: UniverBodyRecord): { wrapper?: UniverBodyRecord; resources: UniverBodyRecord[]; charts: UniverBodyRecord; dataSources: UniverBodyRecord } {
  const resources = Array.isArray(snapshot.resources) ? snapshot.resources.map(bodyRecord) : [], matching = resources.filter(resource => resource.name === DOCUMENT_CHART_PLUGIN)
  if (matching.length > 1) throw new TypeError('文档图表插件资源重复。')
  const wrapper = matching[0], decoded = wrapper?.data === undefined ? {} : typeof wrapper.data === 'string' ? JSON.parse(wrapper.data) : wrapper.data
  assertDocumentWatermarkJson(decoded, false, 64 * 1024 * 1024)
  if (!decoded || typeof decoded !== 'object' || Array.isArray(decoded)) throw new TypeError('文档图表插件资源必须为对象。')
  const value = bodyRecord(decoded), charts = bodyRecord(value.charts), dataSources = bodyRecord(value.dataSources)
  if (Object.keys(charts).length > 10000 || Object.keys(dataSources).length > 10000) throw new RangeError('文档图表插件资源超过数量预算。')
  return { wrapper, resources, charts: cloneModel(charts), dataSources: cloneModel(dataSources) }
}
export function writeDocumentChartPublicSnapshot(model: DocumentModel, snapshot: UniverBodyRecord): void {
  const charts = normalizeDocumentCharts(model.charts, model), placeholders = documentChartPlaceholderIndex(model), plugin = pluginResource(snapshot)
  prepareDocumentChartResourceEdit({ charts }, { charts }, 'rejectIfShared')
  const priorIds = bodyRecord(model.metadata?.documentChartModeledResourceIds)
  for (const key of Array.isArray(priorIds.charts) ? priorIds.charts : []) if (typeof key === 'string') delete plugin.charts[key]
  for (const key of Array.isArray(priorIds.dataSources) ? priorIds.dataSources : []) if (typeof key === 'string') delete plugin.dataSources[key]
  const state = model.drawingState && readDrawingState(model.drawingState), paintOrder = state ? drawingDescendants(indexDrawingState(state), state.rootOrder).filter(ref => ref.kind !== DocDrawingKind.Group).map(ref => ref.id) : [...(model.shapes ?? []), ...charts].map(chart => chart.id), outputs = new Set<UniverBodyRecord>()
  for (const chart of charts) {
    const output = bodyForHost(snapshot, model, chart.placement.host)
    if (!output || outputs.has(output)) continue
    outputs.add(output)
    const existing = Array.isArray(output.drawingsOrder) ? output.drawingsOrder.filter((id): id is string => typeof id === 'string') : Object.keys(bodyRecord(output.drawings)),
      known = [...(model.shapes ?? []), ...charts].filter(item => bodyForHost(snapshot, model, item.placement.host) === output).map(item => item.id), order = [...new Set([...existing, ...known])],
      ranked = order.filter(id => paintOrder.includes(id)).sort((left, right) => paintOrder.indexOf(left) - paintOrder.indexOf(right)); let rank = 0
    output.drawingsOrder = order.map(id => paintOrder.includes(id) ? ranked[rank++]! : id)
  }
  for (const chart of charts) {
    const point = placeholders.get(chart.id)!, host = chart.placement.host, output = bodyForHost(snapshot, model, host)
    if (!output || typeof bodyRecord(output.body).dataStream !== 'string') throw new RangeError('图表没有可保存的公开内容区。')
    const index = documentPublicBodyIndex(model, host), position = index.positions.find(item => item.block.id === point.paragraph.id), span = position?.spans.find(span => span.targetStart <= point.offset && span.targetEnd > point.offset)
    if (!span || span.sourceEnd - span.sourceStart !== span.targetEnd - span.targetStart) throw new RangeError('图表占位的公开边界无法证明。')
    const offset = span.sourceStart + point.offset - span.targetStart, body = bodyRecord(output.body), stream = String(body.dataStream)
    if (stream[offset] !== '\uFFFC' && stream[offset] !== DOCUMENT_BODY_TOKENS.customBlock) throw new RangeError('图表当前公开占位字符已改变。')
    body.dataStream = stream.slice(0, offset) + DOCUMENT_BODY_TOKENS.customBlock + stream.slice(offset + 1)
    const resource = documentChartPublicResource(chart), source = documentChartPublicDataSource(chart), drawing = publicDrawing(chart), ids = documentChartResourceIds(chart), order = Array.isArray(output.drawingsOrder) ? output.drawingsOrder.indexOf(chart.id) : -1
    drawing.officeStudioChart = { version: 1, canonical: cloneModel(chart), projection: projection(resource, source, drawing, point.paragraph.id, point.run.id, host, order) }
    const customs = Array.isArray(body.customBlocks) ? body.customBlocks.map(bodyRecord) : [], at = customs.findIndex(item => item.blockId === chart.id), descriptor = { ...(at < 0 ? {} : customs[at]), startIndex: offset, blockId: chart.id, officeStudio: { version: 1, chartAtom: true, runId: point.run.id } }
    if (at < 0) customs.push(descriptor); else customs[at] = descriptor
    body.customBlocks = customs.sort((left, right) => Number(left.startIndex) - Number(right.startIndex)); output.body = body
    output.drawings = { ...bodyRecord(output.drawings), [chart.id]: drawing }
    if (plugin.charts[ids.chartId] !== undefined && canonical(plugin.charts[ids.chartId]) !== canonical(resource)) throw new RangeError('图表资源身份与未建模来源冲突。')
    if (plugin.dataSources[ids.dataSourceId] !== undefined && canonical(plugin.dataSources[ids.dataSourceId]) !== canonical(source)) throw new RangeError('图表数据源身份与未建模来源冲突。')
    plugin.charts[ids.chartId] = resource; plugin.dataSources[ids.dataSourceId] = source
  }
  snapshot.resources = [...plugin.resources.filter(item => item.name !== DOCUMENT_CHART_PLUGIN), ...(charts.length || plugin.wrapper ? [{ ...plugin.wrapper, name: DOCUMENT_CHART_PLUGIN, data: JSON.stringify({ dataSources: plugin.dataSources, charts: plugin.charts }) }] : [])]
}
export function readDocumentChartPublicSnapshot(candidate: DocumentModel, input: UniverBodyRecord): void {
  const plugin = pluginResource(input), charts: DocumentDrawingChartDTO[] = [], consumed = new Set<string>(), resourceIds = new Set<string>(), sourceIds = new Set<string>(), diagnostics: string[] = [], retained: unknown[] = [], previous = candidate.charts ?? []
  let changedProjection = false
  const restore = (blocks: DocumentModel['blocks'], host?: DocumentDrawingHost) => visitDocumentBlocks(blocks, paragraph => {
    for (const run of paragraph.runs) {
      const custom = bodyRecord(run.metadata?.univerBodyCustomBlock), drawing = bodyRecord(run.metadata?.univerBodyDrawingSource), atom = documentChartAtom(run), id = typeof custom.blockId === 'string' ? custom.blockId : atom?.chartId
      if (drawing.drawingType !== 2) { if (atom) { const metadata = { ...run.metadata }; delete metadata.chartAtom; run.metadata = metadata; retained.push({ drawingId: atom.chartId, reason: 'current-public-owner-removed' }) }; continue }
      if (!id || drawing.drawingId !== undefined && drawing.drawingId !== id || typeof drawing.chartId !== 'string' || consumed.has(id) || run.text !== '\uFFFC') throw new RangeError('图表缺少唯一真实绘图引用。')
      const resource = bodyRecord(plugin.charts[drawing.chartId]), source = bodyRecord(plugin.dataSources[String(resource.dataSourceId)])
      if (resource.id !== drawing.chartId || typeof resource.dataSourceId !== 'string' || source.id !== resource.dataSourceId) throw new RangeError('图表绘图、资源与数据源身份不一致。')
      const extension = bodyRecord(drawing.officeStudioChart), output = bodyForHost(input, candidate, host), order = Array.isArray(output?.drawingsOrder) ? output.drawingsOrder.indexOf(id) : -1,
        proof = projection(resource, source, drawing, paragraph.id, run.id, host, order)
      let chart: DocumentDrawingChartDTO
      if (extension.version === 1 && extension.projection === proof) {
        chart = normalizeDocumentCharts([extension.canonical])[0]!
        if (chart.id !== id || documentChartResourceIds(chart).chartId !== resource.id || documentChartResourceIds(chart).dataSourceId !== source.id) throw new TypeError('图表精确来源身份不一致。')
        const { host: _oldHost, ...placement } = chart.placement
        chart = { ...chart, placement: { ...placement, anchor: { paragraphId: paragraph.id, runId: run.id }, ...(host ? { host } : {}) } }
      } else {
        const data = documentChartDataFromPublic(source, resource), presentation = documentChartPresentationFromPublic(resource, data, diagnostics), transform = bodyRecord(drawing.docTransform), dimensions = bodyRecord(transform.size), image = documentImageFromDrawing(drawing, 'chart-placeholder', Number(dimensions.width ?? 480), Number(dimensions.height ?? 320), 0),
          { officeStudioChart: _extension, ...fixedDrawing } = drawing
        chart = normalizeDocumentCharts([compact({ ...presentation, id, data, geometry: drawingAffineFromFrame({ left: 0, top: 0, width: image.width, height: image.height }, image.angle ?? 0),
          name: drawing.name, description: drawing.description, visible: drawing.hidden !== true, selectable: drawing.selectable !== false,
          placement: { anchor: { paragraphId: paragraph.id, runId: run.id }, ...(host ? { host } : {}), wrappingStyle: image.wrappingStyle,
            ...(image.wrappingStyle === DocWrapStyle.Inline ? {} : { positionH: image.positionH, positionV: image.positionV }), distances: image.distances, wrapSide: image.wrapSide, allowOverlap: drawing.allowOverlap, layoutInCell: drawing.layoutInCell, lockAnchor: drawing.locked },
          metadata: { publicChartIds: { chartId: resource.id, dataSourceId: source.id }, publicChartSource: resource, publicChartDataSource: source, publicDrawingSource: fixedDrawing } })])[0]!
        if (extension.version === 1) retained.push({ drawingId: id, canonical: extension.canonical, reason: 'current-fixed-projection-changed' })
        changedProjection = true
      }
      setDocumentChartAtom(run, id); charts.push(chart); consumed.add(id); resourceIds.add(resource.id); sourceIds.add(source.id)
    }
  })
  restore(candidate.blocks)
  for (const entry of documentStoredBlockHosts(candidate)) restore(entry.blocks, entry.host)
  for (const chart of previous) if (!consumed.has(chart.id)) retained.push({ drawingId: chart.id, canonical: chart, reason: 'current-public-owner-removed' })
  candidate.charts = normalizeDocumentCharts(charts, candidate)
  prepareDocumentChartResourceEdit({ charts: candidate.charts }, candidate, 'rejectIfShared')
  if (candidate.drawingState && (changedProjection || previous.some(chart => !consumed.has(chart.id)))) { retained.push({ drawingState: candidate.drawingState, reason: 'current-public-chart-projection-changed' }); delete candidate.drawingState }
  candidate.metadata = { ...candidate.metadata, documentChartModeledResourceIds: { charts: [...resourceIds], dataSources: [...sourceIds] },
    ...(retained.length ? { documentChartRetainedSource: retained } : {}), ...(diagnostics.length ? { documentChartImportDiagnostics: diagnostics } : {}) }
}
