import { DocDrawingKind } from '../domain/document-kinds'
import type { DocumentModel, DocumentBlock } from '../domain/model.ts'
import type { DocumentDrawingHost, DocumentDrawingShapeDTO, DocumentDrawingGroup, DocumentDrawingRef } from '../domain/document-shapes.ts'
import { assertSheetShapeJson } from '../features/sheet-shapes/sheet-shape-model.ts'
import { normalizeDocumentShape, normalizeDocumentShapes } from '../features/document/shapes/document-shape-model.ts'
import { normalizeDocumentDrawingState } from '../features/document/shapes/document-drawing-state.ts'
import { setDocumentShapeAtom } from '../features/document/shapes/document-shape-anchors.ts'
import { documentStoredBlockHosts, documentBlockHostId } from '../features/document/model/document-block-host.ts'
import { visitDocumentBlocks } from '../features/document/model/document-structural-blocks.ts'
import { drawingDescendants, indexDrawingState } from '../features/drawing-groups/drawing-group-model.ts'
import { rebindDocumentShapeNativeSource, rebindDocumentGroupNativeSource } from '../features/document/shapes/document-shape-native-source.ts'
import { materializeImportedSmartArt } from '../features/sheet-shapes/sheet-smart-art-import.ts'
import { hydrateImportedShapeMedia, hydrateImportedShapeMediaValues } from '../features/sheet-shapes/sheet-shape-import-media.ts'
import { documentImageAtom } from '../features/document/images/document-image-atom.ts'
import type { DocumentDrawingChartDTO } from '../domain/document-charts.ts'
import { normalizeDocumentCharts, setDocumentChartAtom } from '../features/document/charts/document-chart-model.ts'

/** The parser established the actual native drawing/resource identity before
 * the one Duke parse. Domain paragraph/run/host IDs are rebound only to its
 * current real U+FFFC reference, never guessed from an Office local node ID. */
export function applyImportedDocumentShapes(model: DocumentModel, value: unknown, state: unknown, decodeText?: (value: unknown, shapeId: string) => DocumentModel, chartValues?: unknown): void {
  if ((value === undefined || value === null) && (state === undefined || state === null) && chartValues === undefined) return
  value ??= []
  assertSheetShapeJson(value)
  if (!Array.isArray(value)) throw new TypeError('Office 文档形状集合无效。')
  const authors = value.map(value => {
    const input = JSON.parse(JSON.stringify(value)) as DocumentDrawingShapeDTO
    const source = input.metadata?.officeDocumentShapeText
    if (decodeText && source && typeof source === 'object' && !Array.isArray(source) && Reflect.get(source, 'version') === 1) {
      const document = decodeText(Reflect.get(source, 'document'), input.id)
      input.shapeData = { ...input.shapeData, version: 1, text: { ...input.shapeData?.text, text: input.shapeData?.text?.text ?? '', document } }
      const native = input.metadata?.officeDocumentShapeSource
      if (native && typeof native === 'object' && !Array.isArray(native)) {
        const baseline = Reflect.get(native, 'baseline') as { shapeData?: DocumentDrawingShapeDTO['shapeData'] } | undefined
        if (baseline?.shapeData) baseline.shapeData = { ...baseline.shapeData, text: JSON.parse(JSON.stringify(input.shapeData.text)) }
      }
      delete input.metadata!.officeDocumentShapeText
    }
    return normalizeDocumentShape(materializeImportedSmartArt(hydrateImportedShapeMedia(input)))
  }), byId = new Map(authors.map(shape => [shape.id, shape]))
  if (byId.size !== authors.length) throw new TypeError('原生 Office 形状作者标识重复。')
  const authorBytes = new Map(authors.map(shape => [shape.id, new TextEncoder().encode(JSON.stringify(shape)).byteLength]))
  const chartAuthors = normalizeDocumentCharts(chartValues), chartById = new Map(chartAuthors.map(chart => [chart.id, chart]))
  const chartBytes = new Map(chartAuthors.map(chart => [chart.id, new TextEncoder().encode(JSON.stringify(chart)).byteLength]))
  const charts: DocumentDrawingChartDTO[] = [], seenCharts = new Set<string>(), ownerChartMaps = new Map<string, Map<string, string>>()
  let ownedBytes = 0
  const shapes: DocumentDrawingShapeDTO[] = [], seen = new Set<string>(), runIds = new Set<string>(), ownerMaps = new Map<string, Map<string, string>>(), ownerImageMaps = new Map<string, Map<string, string>>()
  const ownerHosts = new Map<string, DocumentDrawingHost | undefined>()
  const owner = (host?: DocumentDrawingHost) => host ? documentBlockHostId(host) : ''
  const collect = (blocks: readonly DocumentBlock[], host?: DocumentDrawingHost) => {
    const key = owner(host), ids = ownerMaps.get(key) ?? new Map<string, string>(); ownerMaps.set(key, ids)
    ownerHosts.set(key, host)
    const images = ownerImageMaps.get(key) ?? new Map<string, string>(); ownerImageMaps.set(key, images)
    const chartIds = ownerChartMaps.get(key) ?? new Map<string, string>(); ownerChartMaps.set(key, chartIds)
    visitDocumentBlocks(blocks, paragraph => {
      for (const run of paragraph.runs) {
        const image = documentImageAtom(run)
        if (image) {
          const sourceId = typeof run.metadata?.officeImportedImageId === 'string' ? run.metadata.officeImportedImageId : image.imageId
          if (images.has(sourceId)) throw new RangeError('同一原生图片在内容区内有重复引用。')
          images.set(sourceId, image.imageId)
        }
        const chartAtom = run.metadata?.chartAtom
        if (chartAtom !== undefined) {
          assertSheetShapeJson(chartAtom)
          if (!chartAtom || typeof chartAtom !== 'object' || Array.isArray(chartAtom) || Reflect.get(chartAtom, 'version') !== 1
            || typeof Reflect.get(chartAtom, 'chartId') !== 'string' || run.text !== '\uFFFC'
            || Object.keys(chartAtom).some(key => !['version', 'chartId', 'runId'].includes(key))) throw new TypeError('原生 Office 图表引用无效。')
          const sourceId = Reflect.get(chartAtom, 'chartId') as string, author = chartById.get(sourceId)
          if (!author || chartIds.has(sourceId) || runIds.has(run.id)) throw new RangeError('同一原生图表在内容区内有重复或未知引用。')
          ownedBytes += chartBytes.get(sourceId)!
          if (ownedBytes > 32 * 1024 * 1024 || charts.length + shapes.length >= 10000) throw new RangeError('Office 绘图作者超过数量或32MiB预算。')
          const id = seenCharts.has(sourceId) ? `chart-${crypto.randomUUID()}` : sourceId
          seenCharts.add(sourceId); runIds.add(run.id); chartIds.set(sourceId, id); setDocumentChartAtom(run, id)
          const { host: _oldHost, ...placement } = author.placement
          const chart: DocumentDrawingChartDTO = { ...JSON.parse(JSON.stringify(author)), id,
            placement: { ...placement, anchor: { paragraphId: paragraph.id, runId: run.id }, ...(host ? { host: { ...host } } : {}) } }
          charts.push(chart)
        }
        const atom = run.metadata?.shapeAtom
        if (atom === undefined) continue
        assertSheetShapeJson(atom)
        if (!atom || typeof atom !== 'object' || Array.isArray(atom) || Reflect.get(atom, 'version') !== 1
          || typeof Reflect.get(atom, 'shapeId') !== 'string' || run.text !== '\uFFFC'
          || Object.keys(atom).some(key => !['version', 'shapeId', 'runId'].includes(key))) throw new TypeError('原生 Office 形状引用无效。')
        const sourceId = Reflect.get(atom, 'shapeId') as string, author = byId.get(sourceId)
        if (!author || ids.has(sourceId) || runIds.has(run.id)) throw new RangeError('同一原生形状在内容区内有重复或未知的实际引用。')
        ownedBytes += authorBytes.get(sourceId)!
        if (ownedBytes > 32 * 1024 * 1024) throw new RangeError('Office 共用内容区的形状作者超过32MiB预算。')
        const id = seen.has(sourceId) ? `shape-${crypto.randomUUID()}` : sourceId
        seen.add(sourceId); runIds.add(run.id); ids.set(sourceId, id); setDocumentShapeAtom(run, id)
        const { host: _oldHost, ...placement } = author.placement
        const shape: DocumentDrawingShapeDTO = { ...JSON.parse(JSON.stringify(author)), id,
          placement: { ...placement, anchor: { paragraphId: paragraph.id, runId: run.id }, ...(host ? { host: { ...host } } : {}) } }
        if (id !== sourceId) shape.metadata = { ...shape.metadata, officeImportedShapeOwner: { sourceShapeId: sourceId, contentOwner: key } }
        if (shapes.length >= 10000) throw new RangeError('Office 共用内容区的形状副本超过数量预算。')
        shapes.push(shape)
      }
    })
  }
  collect(model.blocks)
  for (const entry of documentStoredBlockHosts(model)) collect(entry.blocks, entry.host)
  if (seen.size !== authors.length) throw new RangeError('原生 Office 形状缺少当前内容区中的实际引用。')
  if (seenCharts.size !== chartAuthors.length) throw new RangeError('原生 Office 图表缺少当前内容区中的实际引用。')
  for (const shape of shapes) {
    const ids = ownerMaps.get(owner(shape.placement.host))!, connector = shape.shapeData?.connector
    if (connector) {
      const endpoint = (point: typeof connector.start): typeof connector.start => {
        if (!point.shapeId) return point
        const target = ids.get(point.shapeId)
        if (target) return { ...point, shapeId: target }
        shape.metadata = { ...shape.metadata, retainedImportedShapeConnections: [...(Array.isArray(shape.metadata?.retainedImportedShapeConnections) ? shape.metadata.retainedImportedShapeConnections : []), point] }
        return { x: point.x, y: point.y }
      }
      shape.shapeData = { ...shape.shapeData!, connector: { ...connector, start: endpoint(connector.start), end: endpoint(connector.end) } }
    }
    rebindDocumentShapeNativeSource(shape, ids)
  }
  model.shapes = normalizeDocumentShapes(shapes, model)
  model.charts = normalizeDocumentCharts(charts, model)
  if (state === undefined || state === null) return
  assertSheetShapeJson(state)
  const sourceState = normalizeDocumentDrawingState(state)!, index = indexDrawingState(sourceState), groups: DocumentDrawingGroup[] = [], roots: DocumentDrawingRef[] = [], seenGroups = new Set<string>()
  const representedGroups = new Set<string>()
  for (const [key, ids] of ownerMaps) {
    const groupIds = new Map<string, string>()
    for (const group of sourceState.groups) {
      const leaves = drawingDescendants(index, [{ kind: 'group', id: group.id }]).filter(ref => ref.kind !== DocDrawingKind.Group)
      const imageIds = ownerImageMaps.get(key)!
      if (!leaves.length || leaves.some(ref => ref.kind === DocDrawingKind.Shape ? !ids.has(ref.id) : ref.kind === DocDrawingKind.Image ? !imageIds.has(ref.id) : ref.kind === DocDrawingKind.Chart ? !ownerChartMaps.get(key)!.has(ref.id) : true)) continue
      const id = seenGroups.has(group.id) ? `group-${crypto.randomUUID()}` : group.id; seenGroups.add(group.id); groupIds.set(group.id, id)
      representedGroups.add(group.id)
    }
    const ref = (value: DocumentDrawingRef): DocumentDrawingRef | undefined => {
      const id = value.kind === 'group' ? groupIds.get(value.id) : value.kind === 'shape' ? ids.get(value.id) : value.kind === 'image' ? ownerImageMaps.get(key)?.get(value.id) : value.kind === 'chart' ? ownerChartMaps.get(key)?.get(value.id) : undefined
      return id ? { kind: value.kind, id } : undefined
    }
    const local = sourceState.groups.flatMap(group => {
      const id = groupIds.get(group.id); if (!id) return []
      const { host: _oldHost, ...content } = JSON.parse(JSON.stringify(group)) as DocumentDrawingGroup
      const host = ownerHosts.get(key)
      return [{ ...content, id, members: group.members.map(member => ref(member)!), ...(host ? { host: { ...host } } : {}) }]
    })
    for (const group of local) {
      const raw = group.metadata?.officeDocumentGroupSource
      if (!raw || typeof raw !== 'object' || Array.isArray(raw) || Reflect.get(raw, 'version') !== 1) continue
      rebindDocumentGroupNativeSource(group, ids, groupIds, ownerImageMaps.get(key), ownerChartMaps.get(key))
      const source = raw as Record<string, unknown>, baseline = source.baseline
      hydrateImportedShapeMediaValues(baseline)
      // Rich text is hydrated from the parser's current txbxContent. Rebind
      // only that representation; the original frame/paint remains the proof.
      const nativeAuthors = baseline && typeof baseline === 'object' && !Array.isArray(baseline) ? Reflect.get(baseline, 'authors') : undefined
      if (nativeAuthors && typeof nativeAuthors === 'object' && !Array.isArray(nativeAuthors)) for (const shape of model.shapes!) {
        const native = Reflect.get(nativeAuthors, shape.id), data = native && typeof native === 'object' ? Reflect.get(native, 'shapeData') : undefined
        if (data && typeof data === 'object' && !Array.isArray(data) && shape.shapeData?.text?.document) Reflect.set(data, 'text', JSON.parse(JSON.stringify(shape.shapeData.text)))
      }
    }
    groups.push(...local)
    roots.push(...sourceState.rootOrder.flatMap(value => { const mapped = ref(value); return mapped ? [mapped] : [] }))
  }
  if (sourceState.groups.some(group => !representedGroups.has(group.id))) {
    model.metadata = { ...model.metadata, retainedImportedDrawingState: JSON.parse(JSON.stringify(state)) }
  }
  model.drawingState = normalizeDocumentDrawingState({ version: 1, revision: sourceState.revision, groups, rootOrder: roots }, model)
}
