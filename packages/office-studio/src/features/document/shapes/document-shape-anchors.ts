import { DocDrawingKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel, InlineRun } from '../../../domain/model'
import type { DocumentDrawingHost, DocumentDrawingShapeDTO, DocumentShapeAtom } from '../../../domain/document-shapes'
import { assertSheetShapeJson } from '../../sheet-shapes/sheet-shape-model'
import { visitDocumentBlocks } from '../model/document-structural-blocks'
import { documentEditingBlockHost, documentStoredBlockHosts, sameDocumentBlockHost } from '../model/document-block-host'
import { normalizeDocumentDrawingHost, normalizeDocumentShape, normalizeDocumentShapes } from './document-shape-model'
import {reconcileDocumentDrawingOwners} from './document-drawing-state'

export const DOCUMENT_SHAPE_ATOM = '\uFFFC'
export interface DocumentShapePlaceholder {
  shapeId: string
  paragraph: DocumentBlock
  run: InlineRun
  offset: number
  host?: DocumentDrawingHost
}
export function documentShapeAtom(run: Pick<InlineRun, 'id' | 'text' | 'metadata'>): DocumentShapeAtom | undefined {
  const metadataProperty = Object.getOwnPropertyDescriptor(run, 'metadata')
  if (metadataProperty && (!metadataProperty.enumerable || !('value' in metadataProperty))) throw new TypeError('文档形状字符来源必须是普通数据字段。')
  const metadata = metadataProperty?.value
  const property = metadata && typeof metadata === 'object' ? Object.getOwnPropertyDescriptor(metadata, 'shapeAtom') : undefined
  if (property && (!property.enumerable || !('value' in property))) throw new TypeError('文档形状占位引用不能包含访问器或隐藏字段。')
  const value = property?.value
  if (value === undefined) return undefined
  assertSheetShapeJson(value)
  if (!value || typeof value !== 'object' || Array.isArray(value) || Reflect.get(value, 'version') !== 1
    || typeof Reflect.get(value, 'shapeId') !== 'string' || !Reflect.get(value, 'shapeId').trim()
    || Reflect.get(value, 'runId') !== run.id || run.text !== DOCUMENT_SHAPE_ATOM
    || Object.keys(value).some(key => !['version','shapeId','runId'].includes(key))) throw new TypeError('文档形状占位字符或稳定引用无效。')
  return { version: 1, shapeId: Reflect.get(value, 'shapeId'), runId: run.id }
}
export function setDocumentShapeAtom(run: InlineRun, shapeId: string): void {
  if (!shapeId.trim() || shapeId.length > 4096 || !run.id) throw new TypeError('文档形状需要真实的对象与字符标识。')
  run.text = DOCUMENT_SHAPE_ATOM
  run.metadata = { ...run.metadata, shapeAtom: { version: 1, shapeId, runId: run.id } satisfies DocumentShapeAtom }
}
/** Borrow the real authoritative paragraph/run tree without cloning a model
 * (clone validation itself calls this function). No cached absolute offsets. */
export function documentShapePlaceholderIndex(model: DocumentModel): Map<string, DocumentShapePlaceholder> {
  const result = new Map<string, DocumentShapePlaceholder>(), runOwners = new Set<string>()
  const index = (blocks: readonly DocumentBlock[], host?: DocumentDrawingHost) => visitDocumentBlocks(blocks, paragraph => {
    let offset = 0
    for (const run of paragraph.runs) {
      const atom = documentShapeAtom(run)
      if (atom) {
        if (result.has(atom.shapeId) || runOwners.has(run.id)) throw new TypeError('文档形状占位引用被多个位置或内容区共享。')
        if (result.size >= 10000) throw new RangeError('文档形状占位数量超过预算。')
        runOwners.add(run.id)
        result.set(atom.shapeId, { shapeId: atom.shapeId, paragraph, run, offset, ...(host ? { host: { ...host } } : {}) })
      }
      offset += run.text.length
    }
  })
  const marker = model.metadata?.documentEditingBlockSourceHost
  index(model.blocks, marker === undefined ? documentEditingBlockHost(model) : normalizeDocumentDrawingHost(marker))
  for (const entry of documentStoredBlockHosts(model)) index(entry.blocks, entry.host)
  return result
}
export function assertDocumentShapePlaceholderOwners(shapes: readonly DocumentDrawingShapeDTO[], index: ReadonlyMap<string, DocumentShapePlaceholder>): void {
  const known = new Set<string>()
  for (const shape of shapes) {
    const target = index.get(shape.id)
    if (!target || target.paragraph.id !== shape.placement.anchor.paragraphId || target.run.id !== shape.placement.anchor.runId
      || !sameDocumentBlockHost(target.host, shape.placement.host)) throw new RangeError('文档形状缺少匹配的真实段落、字符或内容区宿主。')
    known.add(shape.id)
  }
  for (const id of index.keys()) if (!known.has(id)) throw new RangeError('文档形状占位引用没有对应的作者数据。')
}
export function assertDocumentShapePlaceholders(model: DocumentModel): void {
  assertDocumentShapePlaceholderOwners(normalizeDocumentShapes(model.shapes), documentShapePlaceholderIndex(model))
}
export interface DocumentShapeAnchorReconciliation { removedShapeIds: string[]; movedShapeIds: string[] }
/** The caller owns a detached full candidate and a single document history.
 * Remove only deleted real objects, rebind surviving run identities after
 * split/merge/relocation, and retain connector free-end fallback coordinates. */
export function reconcileDocumentShapesAfterTextEdit(before: DocumentModel, after: DocumentModel): DocumentShapeAnchorReconciliation {
  const previous = documentShapePlaceholderIndex(before), current = documentShapePlaceholderIndex(after)
  const shapes = (after.shapes ?? []).map(normalizeDocumentShape), knownBefore = new Set((before.shapes ?? []).map(shape => shape.id))
  for (const shape of shapes) if (!current.has(shape.id) && !previous.has(shape.id)) throw new RangeError('新增文档形状必须与真实占位引用在同一事务中创建。')
  const removedShapeIds = (before.shapes ?? []).filter(shape => previous.has(shape.id) && !current.has(shape.id)).map(shape => shape.id)
  const removed = new Set(removedShapeIds), movedShapeIds: string[] = []
  const surviving = shapes.filter(shape => !removed.has(shape.id)).map(shape => {
    const point = current.get(shape.id)!, old = previous.get(shape.id)
    if (!old && knownBefore.has(shape.id)) throw new RangeError('文档形状原始占位引用已失效。')
    if (shape.placement.anchor.paragraphId !== point.paragraph.id || shape.placement.anchor.runId !== point.run.id
      || !sameDocumentBlockHost(shape.placement.host, point.host)) movedShapeIds.push(shape.id)
    const { host: _host, ...placement } = shape.placement
    const result: DocumentDrawingShapeDTO = { ...shape, placement: { ...placement,
      anchor: { paragraphId: point.paragraph.id, runId: point.run.id }, ...(point.host ? { host: { ...point.host } } : {}) } }
    const connector = result.shapeData?.connector
    if (connector) {
      const endpoint = (value: typeof connector.start) => value.shapeId && removed.has(value.shapeId) ? { x: value.x, y: value.y } : value
      result.shapeData = { ...result.shapeData!, connector: { ...connector, start: endpoint(connector.start), end: endpoint(connector.end) } }
    }
    return result
  })
  // A paste planner must copy/remap author data together with the atom. Unknown
  // atoms never manufacture shapes or silently borrow another host's owner.
  assertDocumentShapePlaceholderOwners(surviving, current)
  if (after.shapes !== undefined || surviving.length) after.shapes = normalizeDocumentShapes(surviving)
  if (after.drawingState && removed.size) {
    const groups = after.drawingState.groups.map(group => ({ ...group, members: group.members.filter(member => member.kind !== DocDrawingKind.Shape || !removed.has(member.id)) }))
    const empty = new Set<string>(); let changed = true
    while (changed) {
      changed = false
      for (const group of groups) {
        group.members = group.members.filter(member => member.kind !== DocDrawingKind.Group || !empty.has(member.id))
        if (!group.members.length && !empty.has(group.id)) { empty.add(group.id); changed = true }
      }
    }
    after.drawingState = { ...after.drawingState, groups: groups.filter(group => !empty.has(group.id)),
      rootOrder: after.drawingState.rootOrder.filter(member => member.kind === DocDrawingKind.Shape ? !removed.has(member.id) : member.kind !== DocDrawingKind.Group || !empty.has(member.id)),
      revision: after.drawingState.revision + 1 }
  }
  reconcileDocumentDrawingOwners(before,after)
  return { removedShapeIds, movedShapeIds }
}
