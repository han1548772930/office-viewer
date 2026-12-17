import { DocDrawingKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentDrawingHost, DocumentDrawingRef, DocumentDrawingState, DocumentShapePlacement } from '../../../domain/document-shapes'
import type { SheetDrawingRef } from '../../../domain/sheet-drawings'
import { assertSheetShapeJson } from '../../sheet-shapes/sheet-shape-model'
import { readDrawingState, indexDrawingState, drawingDescendants, drawingRefKey } from '../../drawing-groups/drawing-group-model'
import { documentImageEntries } from '../images/document-image-model'
import { documentEditingBlockHost, documentStoredBlockHosts, sameDocumentBlockHost } from '../model/document-block-host'
import { normalizeDocumentDrawingHost, normalizeDocumentShapes, normalizeDocumentShapePlacement } from './document-shape-model'
import { createRun } from '../model/document-model'
import { setDocumentImageAtom } from '../images/document-image-atom'

function documentRef(ref: SheetDrawingRef): DocumentDrawingRef {
  if (ref.kind !== DocDrawingKind.Image && ref.kind !== DocDrawingKind.Shape && ref.kind !== DocDrawingKind.Chart && ref.kind !== DocDrawingKind.Group) throw new TypeError('文档绘图不能包含工作表专有对象。')
  return { kind: ref.kind, id: ref.id }
}
export function documentDrawingLeafPlacement(model: DocumentModel, ref: DocumentDrawingRef): DocumentShapePlacement | undefined {
  if (ref.kind === DocDrawingKind.Shape) return model.shapes?.find(shape => shape.id === ref.id)?.placement
  if (ref.kind === DocDrawingKind.Chart) return model.charts?.find(chart => chart.id === ref.id)?.placement
  if (ref.kind !== DocDrawingKind.Image) return undefined
  const marker = model.metadata?.documentEditingBlockSourceHost, current = marker === undefined ? documentEditingBlockHost(model) : normalizeDocumentDrawingHost(marker),
    parts = [{ blocks: model.blocks, host: current }, ...documentStoredBlockHosts(model)]
  for (const part of parts) {
    const entry = documentImageEntries({ blocks: part.blocks }).find(entry => entry.imageId === ref.id)
    if (!entry) continue
    const image = entry.image
    return { anchor: { paragraphId: entry.block.id, runId: entry.inline?.run.id ?? `block:${entry.block.id}` }, ...(part.host ? { host: part.host } : {}), wrappingStyle: image.wrappingStyle ?? 'inline',
      ...(image.positionH ? { positionH: image.positionH } : {}), ...(image.positionV ? { positionV: image.positionV } : {}), ...(image.distances ? { distances: image.distances } : {}), ...(image.wrapSide ? { wrapSide: image.wrapSide } : {}) }
  }
  return undefined
}
/** Legacy block pictures become the existing inline picture author inside the
 * same real block. Groups then use a genuine U+FFFC run in every content host. */
export function materializeDocumentGroupImageAnchors(model: DocumentModel): void {
  if (!model.drawingState?.groups.length) return
  const state = readDrawingState(model.drawingState), graph = indexDrawingState(state), grouped = new Set(state.groups.flatMap(group => drawingDescendants(graph, [{ kind: 'group' as const, id: group.id }])).filter(ref => ref.kind === DocDrawingKind.Image).map(ref => ref.id))
  for (const part of [{ blocks: model.blocks }, ...documentStoredBlockHosts(model)]) for (const entry of documentImageEntries(part)) {
    if (entry.inline || !grouped.has(entry.imageId)) continue
    const { image: _image, ...metadata } = entry.block.metadata, run = createRun('\uFFFC', { metadata })
    setDocumentImageAtom(run, entry.imageId, entry.image)
    entry.block.type = 'paragraph'; entry.block.runs = [...entry.block.runs, run]; entry.block.metadata = metadata
    for (const group of model.drawingState.groups) if (group.placement?.anchor.paragraphId === entry.block.id && group.placement.anchor.runId === `block:${entry.block.id}`) group.placement.anchor.runId = run.id
  }
}
export function documentDrawingLeafOwners(model: DocumentModel): Map<string, { ref: DocumentDrawingRef; host?: DocumentDrawingHost }> {
  const owners = new Map<string, { ref: DocumentDrawingRef; host?: DocumentDrawingHost }>()
  const add = (ref: DocumentDrawingRef, host?: DocumentDrawingHost) => {
    const key = drawingRefKey(ref)
    if (owners.has(key)) throw new TypeError('文档绘图标识被多个内容区共享。')
    owners.set(key, { ref, ...(host ? { host: { ...host } } : {}) })
  }
  for (const shape of normalizeDocumentShapes(model.shapes)) add({ kind: 'shape', id: shape.id }, shape.placement.host)
  for(const chart of model.charts??[])add({kind:'chart',id:chart.id},chart.placement.host)
  const marker = model.metadata?.documentEditingBlockSourceHost
  const host = marker === undefined ? documentEditingBlockHost(model) : normalizeDocumentDrawingHost(marker)
  for (const image of documentImageEntries(model)) add({ kind: 'image', id: image.imageId }, host)
  for (const entry of documentStoredBlockHosts(model)) for (const image of documentImageEntries({ blocks: entry.blocks })) add({ kind: 'image', id: image.imageId }, entry.host)
  return owners
}
/** Reuse the existing pure graph reader/index/walk. Docs adds its allowed leaf
 * kinds and real content-owner constraints; it never invents a worksheet. */
export function normalizeDocumentDrawingState(value: unknown, document?: DocumentModel): DocumentDrawingState | undefined {
  if (value === undefined) return undefined
  assertSheetShapeJson(value)
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.keys(value).some(key => !['version','revision','rootOrder','groups'].includes(key))) throw new TypeError('文档绘图层级字段无效。')
  const rawGroups = Reflect.get(value, 'groups')
  if (!Array.isArray(rawGroups) || rawGroups.length > 10000) throw new RangeError('文档绘图组合超过数量预算。')
  const rawHosts = new Map<string, DocumentDrawingHost>()
  for (const group of rawGroups) {
    if (!group || typeof group !== 'object' || Array.isArray(group) || Object.keys(group).some(key => !['id','members','frame','host','placement','name','description','visible','selectable','metadata'].includes(key))) throw new TypeError('文档组合字段无效。')
    const host = Reflect.get(group, 'host')
    if (host !== undefined) rawHosts.set(String(Reflect.get(group, 'id')), normalizeDocumentDrawingHost(host))
  }
  const shared = readDrawingState(value), graph = indexDrawingState(shared)
  const groups = shared.groups.map(group => {const raw=rawGroups.find(value=>Reflect.get(value,'id')===group.id),placement=raw&&Reflect.get(raw,'placement');return ({ ...group, members: group.members.map(documentRef), ...(rawHosts.has(group.id) ? { host: rawHosts.get(group.id)! } : {}),...(placement?{placement:normalizeDocumentShapePlacement(placement)}:{}) })})
  const state: DocumentDrawingState = { version: 1, revision: shared.revision, rootOrder: shared.rootOrder.map(documentRef), groups }
  if (!document) return state
  const owners = documentDrawingLeafOwners(document)
  for (const ref of graph.refs.values()) if (ref.kind !== DocDrawingKind.Group && !owners.has(drawingRefKey(ref))) {
    // DOC-19 chart is a valid graph kind; its canonical owner adapter must be
    // supplied before a typed chart reference can be accepted as live content.
    throw new RangeError('文档绘图层级引用缺少对应的真实对象：' + drawingRefKey(ref))
  }
  for (const owner of owners.values()) if (!graph.refs.has(drawingRefKey(owner.ref))) state.rootOrder.push(owner.ref)
  for (const group of state.groups) {
    const refs = drawingDescendants(graph, [{ kind: 'group', id: group.id }]).filter(ref => ref.kind !== DocDrawingKind.Group), children = refs.map(ref => owners.get(drawingRefKey(ref))!)
    const expected = group.host ?? children[0]?.host
    if (children.some(child => !sameDocumentBlockHost(child.host, expected))) throw new RangeError('文档组合的成员必须属于同一真实内容区。')
    if (expected) group.host = { ...expected }
    if(group.placement&&!sameDocumentBlockHost(group.placement.host,expected))throw new RangeError('文档组合的排版锚点必须位于成员所属内容区。')
    const placements = refs.map(ref => documentDrawingLeafPlacement(document, documentRef(ref))).filter((placement): placement is DocumentShapePlacement => !!placement)
    if (!group.placement && placements[0]) group.placement = { ...placements[0], anchor: { ...placements[0].anchor } }
    if (group.placement && !placements.some(placement => placement.anchor.paragraphId === group.placement!.anchor.paragraphId && placement.anchor.runId === group.placement!.anchor.runId)) throw new RangeError('文档组合锚点不属于其真实成员。')
  }
  return state
}

export function documentDrawingStateForHost(model: DocumentModel, host: DocumentDrawingHost): DocumentDrawingState | undefined {
  const state = normalizeDocumentDrawingState(model.drawingState, model)
  if (!state) return undefined
  const owners = documentDrawingLeafOwners(model), groups = state.groups.filter(group => sameDocumentBlockHost(group.host, host))
  const groupIds = new Set(groups.map(group => group.id))
  return { version: 1, revision: state.revision, groups,
    rootOrder: state.rootOrder.filter(ref => ref.kind === DocDrawingKind.Group ? groupIds.has(ref.id) : sameDocumentBlockHost(owners.get(drawingRefKey(ref))?.host, host)) }
}

export function mergeDocumentDrawingHostState(before: DocumentModel, host: DocumentDrawingHost, scoped: DocumentModel): DocumentDrawingState | undefined {
  const source = normalizeDocumentDrawingState(before.drawingState, before), local = normalizeDocumentDrawingState(scoped.drawingState, scoped)
  if (!source && !local) return undefined
  const oldPart = documentDrawingStateForHost(before, host), oldRefs = new Set(oldPart?.rootOrder.map(drawingRefKey)
    ?? [...documentDrawingLeafOwners(before).values()].filter(owner => sameDocumentBlockHost(owner.host, host)).map(owner => drawingRefKey(owner.ref))), oldGroups = new Set(oldPart?.groups.map(group => group.id))
  const localRoots = local?.rootOrder ?? [...documentDrawingLeafOwners(scoped).values()].map(owner => owner.ref)
  const rootOrder = source?.rootOrder ?? [...documentDrawingLeafOwners(before).values()].map(owner => owner.ref)
  const at = rootOrder.findIndex(ref => oldRefs.has(drawingRefKey(ref))), remaining = rootOrder.filter(ref => !oldRefs.has(drawingRefKey(ref)))
  remaining.splice(at < 0 ? remaining.length : at, 0, ...localRoots)
  const foreignGroups = source?.groups.filter(group => !oldGroups.has(group.id)) ?? [], foreignIds = new Set(foreignGroups.map(group => group.id))
  if (local?.groups.some(group => foreignIds.has(group.id))) throw new RangeError('文档组合标识不能跨内容区复用。')
  return { version: 1, revision: Math.max(source?.revision ?? 0, local?.revision ?? 0), rootOrder: remaining, groups: [...foreignGroups, ...(local?.groups ?? [])] }
}
export function reconcileDocumentDrawingOwners(before:DocumentModel,after:DocumentModel):void{
  if(!after.drawingState)return
  const old=documentDrawingLeafOwners(before),current=documentDrawingLeafOwners(after),removed=new Set([...old.keys()].filter(key=>!current.has(key))),state=after.drawingState,empty=new Set<string>()
  for(const group of state.groups)group.members=group.members.filter(ref=>ref.kind===DocDrawingKind.Group||!removed.has(drawingRefKey(ref)))
  let changed=true;while(changed){changed=false;for(const group of state.groups){group.members=group.members.filter(ref=>ref.kind!==DocDrawingKind.Group||!empty.has(ref.id));if(!group.members.length&&!empty.has(group.id)){empty.add(group.id);changed=true}}}
  state.groups=state.groups.filter(group=>!empty.has(group.id));state.rootOrder=state.rootOrder.filter(ref=>ref.kind===DocDrawingKind.Group?!empty.has(ref.id):!removed.has(drawingRefKey(ref)))
  if(removed.size||empty.size)state.revision++
  const graph = indexDrawingState(readDrawingState(state))
  for (const group of state.groups) {
    const placements = drawingDescendants(graph, [{ kind: 'group', id: group.id }]).filter(ref => ref.kind !== DocDrawingKind.Group).map(ref => documentDrawingLeafPlacement(after, documentRef(ref))).filter((placement): placement is DocumentShapePlacement => !!placement),
      current = placements.find(placement => placement.anchor.runId === group.placement?.anchor.runId) ?? placements[0]
    if (current) group.placement = { ...(group.placement ?? current), anchor: { ...current.anchor }, ...(current.host ? { host: current.host } : {}) }
  }
}

export interface DocumentDrawingEffectiveProperties { visible: boolean; selectable: boolean; rank: number }
/** Shared by painting and hit testing. Ancestor locks hide/select a group as
 * one object while preserving the leaf's own authored property for ungroup. */
export function documentDrawingEffectiveProperties(model: DocumentModel): Map<string, DocumentDrawingEffectiveProperties> {
  const properties = new Map<string, DocumentDrawingEffectiveProperties>(),
    shapes = new Map((model.shapes ?? []).map(shape => [shape.id, shape])), charts = new Map((model.charts ?? []).map(chart => [chart.id, chart])),
    state = model.drawingState && readDrawingState(model.drawingState), groups = new Map(state?.groups.map(group => [group.id, group]) ?? [])
  const roots = state?.rootOrder ?? [...documentDrawingLeafOwners(model).values()].map(owner => owner.ref),
    stack = [...roots].reverse().map(ref => ({ ref, visible: true, selectable: true }))
  let rank = 0
  while (stack.length) {
    const current = stack.pop()!, key = drawingRefKey(current.ref)
    if (properties.has(key)) continue
    const author = current.ref.kind === DocDrawingKind.Group ? groups.get(current.ref.id) : current.ref.kind === DocDrawingKind.Shape ? shapes.get(current.ref.id) : current.ref.kind === DocDrawingKind.Chart ? charts.get(current.ref.id) : undefined,
      visible = current.visible && author?.visible !== false, selectable = visible && current.selectable && author?.selectable !== false
    properties.set(key, { visible, selectable, rank: rank++ })
    if (current.ref.kind === DocDrawingKind.Group) for (const ref of [...groups.get(current.ref.id)?.members ?? []].reverse()) stack.push({ ref: documentRef(ref), visible, selectable })
  }
  return properties
}
