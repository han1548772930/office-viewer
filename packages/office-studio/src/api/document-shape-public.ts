import { DocDrawingKind, DocHostKind, DocNoteKind, DocWrapStyle } from '../domain/document-kinds'
import { createBlankDocument, type DocumentModel } from '../domain/model'
import type { DocumentDrawingHost, DocumentDrawingShapeDTO } from '../domain/document-shapes'
import { cloneModel } from '../domain/serialization'
import { drawingAffineFrame, drawingAffineFromFrame, multiplyDrawingAffine } from '../domain/drawing-affine'
import { assertSheetShapeJson } from '../features/sheet-shapes/sheet-shape-model'
import { sheetShapeDataToPublic, sheetShapeGeometryToPublic } from '../features/sheet-shapes/sheet-shape-public'
import { sheetShapeDataFromPublic, sheetShapeGeometryFromPublic } from '../features/sheet-shapes/sheet-shape-public-input'
import { parseSheetShapeSvgPath } from '../features/sheet-shapes/sheet-shape-svg'
import { normalizeDocumentShape, normalizeDocumentShapes } from '../features/document/shapes/document-shape-model'
import { documentShapeAtom, documentShapePlaceholderIndex, setDocumentShapeAtom } from '../features/document/shapes/document-shape-anchors'
import { documentStoredBlockHosts } from '../features/document/model/document-block-host'
import { visitDocumentBlocks } from '../features/document/model/document-structural-blocks'
import { documentImageFromDrawing } from './document-image-body'
import { documentPublicBodyIndex } from './document-public-body'
import { documentSegmentIdForHost } from './document-segments'
import { DOCUMENT_BODY_TOKENS } from './document-body-types'
import { bodyRecord, type UniverBodyRecord } from './document-body-style'
import { documentFromPublicInput } from './document-input'
import { documentToPublicSnapshot } from './document-output'
import { drawingDescendants, indexDrawingState, readDrawingState } from '../features/drawing-groups/drawing-group-model'

export const DOCUMENT_SHAPE_PLUGIN = 'DOC_SHAPE_PLUGIN'
const compact = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T
const wrapping = { inline: 0, behindText: 1, inFrontOfText: 1, wrapSquare: 3, wrapTopAndBottom: 6 } as const
const decorationBodyViews = new WeakMap<object, UniverBodyRecord>()
function decorationBodyView(content: object): UniverBodyRecord {
  let view = decorationBodyViews.get(content)
  if (!view) {
    view = new Proxy(content as UniverBodyRecord, {
      get(target, property) { return property === 'body' ? target : Reflect.get(target, property) },
      set(target, property, value) { return property === 'body' ? value === target : Reflect.set(target, property, value) },
    })
    decorationBodyViews.set(content, view)
  }
  return view
}
function canonical(value: unknown): string {
  if (Array.isArray(value)) return '[' + value.map(canonical).join(',') + ']'
  if (value && typeof value === 'object') return '{' + Object.keys(value).filter(key => Reflect.get(value, key) !== undefined).sort().map(key => JSON.stringify(key) + ':' + canonical(Reflect.get(value, key))).join(',') + '}'
  return JSON.stringify(value)
}
function publicContent(shape: DocumentDrawingShapeDTO): UniverBodyRecord {
  const definition = shape.source.kind === 'custom' ? shape.source.geometry : shape.source.kind === 'path' ? parseSheetShapeSvgPath(shape.source.path, shape.source.viewBox) : undefined
  return compact({ id: shape.id, name: shape.name, shapeType: shape.source.kind === 'preset' ? shape.source.preset : 'none',
    shapeData: { ...sheetShapeDataToPublic(shape.shapeData ?? { version: 1 }, { encodeDocument: document => documentToPublicSnapshot({ ...document, id: document.id ?? 'shape-text' }) }), shapeType: shape.source.kind === 'preset' ? shape.source.preset : 'none',
      ...(shape.source.kind === 'path' ? {} : { adjustValues: shape.source.adjustments }),
      ...(definition ? { isCustom: true, customGeometry: sheetShapeGeometryToPublic(definition) } : {}) } })
}
function publicDrawing(shape: DocumentDrawingShapeDTO): UniverBodyRecord {
  const frame = drawingAffineFrame(shape.geometry), placement = shape.placement, angle = Math.atan2(shape.geometry.matrix.b, shape.geometry.matrix.a) * 180 / Math.PI
  return compact({ drawingId: shape.id, drawingType: 1, name: shape.name, title: shape.name ?? '', description: shape.description ?? '',
    hidden: shape.visible === false, selectable: shape.selectable !== false, behindDoc: Number(placement.wrappingStyle === DocWrapStyle.BehindText),
    layoutType: wrapping[placement.wrappingStyle], wrapText: ['both','left','right','largest'].indexOf(placement.wrapSide ?? 'both'),
    distT: placement.distances?.top ?? 0, distR: placement.distances?.right ?? 0, distB: placement.distances?.bottom ?? 0, distL: placement.distances?.left ?? 0,
    allowOverlap: placement.allowOverlap ?? true, layoutInCell: placement.layoutInCell ?? true, locked: placement.lockAnchor ?? false,
    docTransform: { size: { width: frame.width, height: frame.height }, angle,
      ...(placement.wrappingStyle === DocWrapStyle.Inline ? {} : { positionH: placement.positionH ?? { relativeFrom: 0, posOffset: 0 }, positionV: placement.positionV ?? { relativeFrom: 1, posOffset: 0 } }) } })
}
function bodyForHost(snapshot: UniverBodyRecord, model: DocumentModel, host?: DocumentDrawingHost): UniverBodyRecord | undefined {
  if (!host) return snapshot
  const segment = documentSegmentIdForHost(model, host)
  if (host.kind === DocHostKind.Story) return bodyRecord(bodyRecord(snapshot[host.story.toLowerCase().includes('header') ? 'headers' : 'footers'])[segment])
  if (host.kind === DocHostKind.NoteDecoration) {
    const direct = bodyRecord(bodyRecord(snapshot.noteSettings)[host.noteKind])[host.decoration]
    if (host.dormantIndex === undefined && direct && typeof direct === 'object' && !Array.isArray(direct)) return decorationBodyView(direct)
  }
  for (const key of host.kind === DocHostKind.Note ? ['notes',host.noteKind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes'] : [host.noteKind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes']) {
    const value = bodyRecord(snapshot[key])[segment]
    if (value && typeof value === 'object' && !Array.isArray(value)) return value as UniverBodyRecord
  }
  return undefined
}
function projection(resource: UniverBodyRecord, drawing: UniverBodyRecord, paragraphId: string, runId: string, host: DocumentDrawingHost | undefined, order: number): string {
  const { officeStudioShape: _extension, ...fixed } = drawing
  return canonical({ resource, drawing: fixed, paragraphId, runId, host: host ?? null, order })
}

/** Called after the regular body/story/note codecs. One literal U+FFFC becomes
 * one customBlock token; every other stream/range coordinate stays unchanged. */
export function writeDocumentShapePublicSnapshot(model: DocumentModel, snapshot: UniverBodyRecord): void {
  const shapes = normalizeDocumentShapes(model.shapes, model), placeholders = documentShapePlaceholderIndex(model), resources: UniverBodyRecord[] = []
  const state = model.drawingState && readDrawingState(model.drawingState)
  const paintOrder = state ? drawingDescendants(indexDrawingState(state), state.rootOrder).filter(ref => ref.kind !== DocDrawingKind.Group).map(ref => ref.id) : shapes.map(shape => shape.id)
  const outputs = new Set<UniverBodyRecord>()
  for (const shape of shapes) {
    const output = bodyForHost(snapshot, model, shape.placement.host)
    if (!output || outputs.has(output)) continue
    outputs.add(output)
    const existing = Array.isArray(output.drawingsOrder) ? output.drawingsOrder.filter((id): id is string => typeof id === 'string') : Object.keys(bodyRecord(output.drawings))
    const hostShapes = shapes.filter(item => bodyForHost(snapshot, model, item.placement.host) === output).map(item => item.id)
    const ordered = [...new Set([...existing, ...hostShapes])]
    const ranked = ordered.filter(id => paintOrder.includes(id)).sort((a, b) => paintOrder.indexOf(a) - paintOrder.indexOf(b)); let rank = 0
    output.drawingsOrder = ordered.map(id => paintOrder.includes(id) ? ranked[rank++]! : id)
  }
  const originalResources = Array.isArray(snapshot.resources) ? snapshot.resources.map(bodyRecord) : []
  const previous = originalResources.find(resource => resource.name === DOCUMENT_SHAPE_PLUGIN)
  const unknown = new Map<string, UniverBodyRecord>()
  if (previous?.data !== undefined) {
    const value = typeof previous.data === 'string' ? JSON.parse(previous.data) : previous.data
    if (!Array.isArray(value)) throw new TypeError('文档形状插件资源必须为对象数组。')
    for (const item of value) { const raw = bodyRecord(item); if (typeof raw.id === 'string') unknown.set(raw.id, raw) }
  }
  for (const old of model.metadata?.documentShapeModeledIds instanceof Array ? model.metadata.documentShapeModeledIds : []) if (typeof old === 'string') unknown.delete(old)
  for (const shape of shapes) {
    const placeholder = placeholders.get(shape.id)!, host = shape.placement.host, output = bodyForHost(snapshot, model, host)
    if (!output || typeof bodyRecord(output.body).dataStream !== 'string') throw new RangeError('文档形状没有可保存的公开内容区。')
    const index = documentPublicBodyIndex(model, host), position = index.positions.find(position => position.block.id === placeholder.paragraph.id)
    const span = position?.spans.find(span => span.targetStart <= placeholder.offset && span.targetEnd > placeholder.offset)
    if (!span || span.sourceEnd - span.sourceStart !== span.targetEnd - span.targetStart) throw new RangeError('文档形状占位字符的公开边界无法证明。')
    const offset = span.sourceStart + placeholder.offset - span.targetStart, body = bodyRecord(output.body), stream = String(body.dataStream)
    if (stream[offset] !== '\uFFFC' && stream[offset] !== DOCUMENT_BODY_TOKENS.customBlock) throw new RangeError('文档形状公开占位字符已改变。')
    body.dataStream = stream.slice(0, offset) + DOCUMENT_BODY_TOKENS.customBlock + stream.slice(offset + 1)
    const resource = publicContent(shape), drawing = publicDrawing(shape)
    const proof = projection(resource, drawing, placeholder.paragraph.id, placeholder.run.id, host, Array.isArray(output.drawingsOrder) ? output.drawingsOrder.indexOf(shape.id) : -1)
    drawing.officeStudioShape = { version: 1, canonical: cloneModel(shape), projection: proof }
    const drawings = bodyRecord(output.drawings), customs = Array.isArray(body.customBlocks) ? body.customBlocks.map(bodyRecord) : []
    const at = customs.findIndex(item => item.blockId === shape.id)
    const descriptor = { ...(at < 0 ? {} : customs[at]), startIndex: offset, blockId: shape.id, officeStudio: { version: 1, shapeAtom: true, runId: placeholder.run.id } }
    if (at < 0) customs.push(descriptor); else customs[at] = descriptor
    body.customBlocks = customs.sort((left, right) => Number(left.startIndex) - Number(right.startIndex)); output.body = body
    drawings[shape.id] = drawing; output.drawings = drawings
    const order = Array.isArray(output.drawingsOrder) ? output.drawingsOrder.filter((id): id is string => typeof id === 'string') : Object.keys(drawings)
    if (!order.includes(shape.id)) order.push(shape.id); output.drawingsOrder = order
    resources.push(resource); unknown.delete(shape.id)
  }
  resources.push(...unknown.values())
  snapshot.resources = [...originalResources.filter(resource => resource.name !== DOCUMENT_SHAPE_PLUGIN),
    ...(resources.length || previous ? [{ ...previous, name: DOCUMENT_SHAPE_PLUGIN, data: JSON.stringify(resources) }] : [])]
}

/** Pair each current placeholder with fixed resource+frame data. A stale
 * canonical extension is provenance; current public edits always win. */
export function readDocumentShapePublicSnapshot(candidate: DocumentModel, input: UniverBodyRecord): void {
  const plugin = (Array.isArray(input.resources) ? input.resources.map(bodyRecord) : []).filter(resource => resource.name === DOCUMENT_SHAPE_PLUGIN)
  if (plugin.length > 1) throw new TypeError('文档形状插件资源重复。')
  const raw = plugin[0]?.data, decoded = raw === undefined ? [] : typeof raw === 'string' ? JSON.parse(raw) : raw
  assertSheetShapeJson(decoded)
  if (!Array.isArray(decoded) || decoded.length > 10000) throw new TypeError('文档形状插件资源必须为预算内的数组。')
  const byId = new Map<string, UniverBodyRecord>()
  for (const value of decoded) {
    const resource = bodyRecord(value)
    if (typeof resource.id !== 'string' || byId.has(resource.id)) throw new TypeError('文档形状插件身份无效或重复。')
    byId.set(resource.id, resource)
  }
  const shapes: DocumentDrawingShapeDTO[] = [], consumed = new Set<string>(), retained: unknown[] = [], diagnostics: string[] = []
  let changedProjection = false
  const prior = candidate.shapes ?? []
  const restore = (blocks: DocumentModel['blocks'], host?: DocumentDrawingHost) => visitDocumentBlocks(blocks, paragraph => {
    for (const run of paragraph.runs) {
      const custom = bodyRecord(run.metadata?.univerBodyCustomBlock), drawing = bodyRecord(run.metadata?.univerBodyDrawingSource)
      const atom = documentShapeAtom(run), id = typeof custom.blockId === 'string' ? custom.blockId : atom?.shapeId
      const resource = id && byId.get(id)
      if (!id || drawing.drawingType !== 1 || !resource) {
        if (atom) { const metadata = { ...run.metadata }; delete metadata.shapeAtom; run.metadata = metadata; retained.push({ shapeId: atom.shapeId, reason: 'current-placeholder-or-resource-missing' }) }
        continue
      }
      if (consumed.has(id) || run.text !== '\uFFFC') throw new RangeError('文档形状没有唯一的当前占位引用。')
      const extension = bodyRecord(drawing.officeStudioShape), transform = bodyRecord(drawing.docTransform), size = bodyRecord(transform.size)
      const body = bodyForHost(input, candidate, host), order = Array.isArray(body?.drawingsOrder) ? body.drawingsOrder.indexOf(id) : -1
      const proof = projection(resource, drawing, paragraph.id, run.id, host, order)
      let shape: DocumentDrawingShapeDTO
      if (extension.version === 1 && extension.projection === proof) {
        const canonicalShape = normalizeDocumentShape(extension.canonical)
        if (canonicalShape.id !== id) throw new TypeError('文档形状精确来源身份不一致。')
        shape = { ...canonicalShape, placement: { ...canonicalShape.placement, anchor: { paragraphId: paragraph.id, runId: run.id }, ...(host ? { host: { ...host } } : {}) } }
      } else {
        const data = bodyRecord(resource.shapeData), preset = typeof resource.shapeType === 'string' ? resource.shapeType : data.shapeType
        if (typeof preset !== 'string') throw new TypeError('文档形状公开资源缺少预设类型。')
        const image = documentImageFromDrawing(drawing, 'shape-placeholder', Number(size.width ?? 160), Number(size.height ?? 96), 0)
        const geometry = drawingAffineFromFrame({ left: 0, top: 0, width: image.width, height: image.height }, image.angle ?? 0)
        if (transform.flipX === true || transform.flipY === true) geometry.matrix = multiplyDrawingAffine(geometry.matrix,
          { a: transform.flipX ? -1 : 1, b: 0, c: 0, d: transform.flipY ? -1 : 1, e: transform.flipX ? geometry.width : 0, f: transform.flipY ? geometry.height : 0 })
        shape = normalizeDocumentShape(compact({ id, name: drawing.name ?? resource.name, description: drawing.description, visible: drawing.hidden !== true, selectable: drawing.selectable !== false,
          source: data.isCustom === true && data.customGeometry ? { kind: 'custom', geometry: sheetShapeGeometryFromPublic(data.customGeometry), adjustments: data.adjustValues } : { kind: 'preset', preset, adjustments: data.adjustValues },
          geometry, shapeData: sheetShapeDataFromPublic(data, { decodeDocument: snapshot => documentFromPublicInput(snapshot, createBlankDocument()) }), placement: { anchor: { paragraphId: paragraph.id, runId: run.id }, ...(host ? { host } : {}), wrappingStyle: image.wrappingStyle,
            ...(image.wrappingStyle === DocWrapStyle.Inline ? {} : { positionH: image.positionH, positionV: image.positionV }), distances: image.distances, wrapSide: image.wrapSide,
            allowOverlap: drawing.allowOverlap, layoutInCell: drawing.layoutInCell, lockAnchor: drawing.locked },
          metadata: { publicShapeSource: resource, publicDrawingSource: drawing } }))
        if (extension.version === 1) retained.push({ shapeId: id, canonical: extension.canonical, reason: 'current-fixed-projection-changed' })
        changedProjection = true
        diagnostics.push(`形状 ${id} 按当前公开内容和位置恢复；旧精确来源未覆盖当前数据。`)
      }
      setDocumentShapeAtom(run, id); shapes.push(shape); consumed.add(id)
    }
  })
  restore(candidate.blocks)
  for (const entry of documentStoredBlockHosts(candidate)) restore(entry.blocks, entry.host)
  for (const old of prior) if (!consumed.has(old.id)) retained.push({ shapeId: old.id, canonical: old, reason: 'current-public-owner-removed' })
  candidate.shapes = normalizeDocumentShapes(shapes, candidate)
  // A changed public set invalidates the old local-only grouping graph. Keep
  // its source trace instead of inventing missing live member ownership.
  if (candidate.drawingState && (changedProjection || prior.some(shape => !consumed.has(shape.id)))) {
    retained.push({ drawingState: candidate.drawingState, reason: 'current-public-owner-removed' }); delete candidate.drawingState
  }
  candidate.metadata = { ...candidate.metadata, documentShapeModeledIds: [...consumed],
    ...(retained.length ? { documentShapeRetainedSource: retained } : {}), ...(diagnostics.length ? { documentShapeImportDiagnostics: diagnostics } : {}) }
}
