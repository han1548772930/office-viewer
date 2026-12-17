import { DocDrawingKind } from '../../../domain/document-kinds'
import type { DocumentModel, InlineRun } from '../../../domain/model'
import type { DocumentDrawingRef, DocumentDrawingState, DocumentShapePlacement } from '../../../domain/document-shapes'
import { drawingAffineBounds, invertDrawingAffine, multiplyDrawingAffine, normalizeDrawingAffineGeometry, type DrawingAffineGeometry } from '../../../domain/drawing-affine'
import { cloneModel } from '../../../domain/serialization'
import { documentImageEntries, documentImageEntryMetadata, setDocumentImageEntry } from '../images/document-image-model'
import { documentImageAuthorGeometry, documentImageWithGeometry } from '../images/document-image-geometry'
import { documentImageAtom, setDocumentImageAtom } from '../images/document-image-atom'
import { documentShapePlaceholderIndex, setDocumentShapeAtom } from '../shapes/document-shape-anchors'
import { documentChartPlaceholderIndex, setDocumentChartAtom } from '../charts/document-chart-model'
import { documentDrawingLeafPlacement } from '../shapes/document-drawing-state'
import { drawingDescendants, drawingRefKey, indexDrawingState, readDrawingState } from '../../drawing-groups/drawing-group-model'
import { collapsedSelection, findDocumentBlock, runText, textTargets, type DocumentSelection, type RunPatch } from '../model/document-model'
import { assertDocumentTextSelectionEditable } from '../services/document-text-formatting'
import { assertDocumentPermission, permissionTargetsForSelection, type DocumentPermissionContext } from '../permissions/document-permissions'
import type { DocumentDrawingGeometryInput } from './document-drawing-commands'

interface UngroupInput { groupIds: string[]; members: DocumentDrawingGeometryInput[]; pageOrigin: { x: number; y: number }; groupOrigins?: Array<{ groupId: string; x: number; y: number }> }
function point(model: DocumentModel, ref: DocumentDrawingRef) {
  if (ref.kind === DocDrawingKind.Shape) return documentShapePlaceholderIndex(model).get(ref.id)
  if (ref.kind === DocDrawingKind.Chart) return documentChartPlaceholderIndex(model).get(ref.id)
  const entry = ref.kind === DocDrawingKind.Image ? documentImageEntries(model).find(entry => entry.imageId === ref.id) : undefined
  return entry?.inline ? { paragraph: entry.block, run: entry.inline.run, offset: entry.inline.startOffset } : undefined
}
function authorGeometry(model: DocumentModel, ref: DocumentDrawingRef): DrawingAffineGeometry {
  if (ref.kind === DocDrawingKind.Shape) { const shape = model.shapes?.find(shape => shape.id === ref.id); if (shape) return shape.geometry }
  if (ref.kind === DocDrawingKind.Chart) { const chart = model.charts?.find(chart => chart.id === ref.id); if (chart) return chart.geometry }
  if (ref.kind === DocDrawingKind.Group) { const group = model.drawingState?.groups.find(group => group.id === ref.id); if (group) return group.frame }
  if (ref.kind === DocDrawingKind.Image) { const image = documentImageEntries(model).find(image => image.imageId === ref.id); if (image) return documentImageAuthorGeometry(image.image, documentImageEntryMetadata(image)) }
  throw new RangeError('取消组合缺少真实成员几何。')
}
function setGeometry(model: DocumentModel, ref: DocumentDrawingRef, geometry: DrawingAffineGeometry): void {
  const valid = normalizeDrawingAffineGeometry(geometry)
  if (ref.kind === DocDrawingKind.Shape) model.shapes = model.shapes!.map(shape => shape.id === ref.id ? { ...shape, geometry: valid } : shape)
  else if (ref.kind === DocDrawingKind.Chart) model.charts = model.charts!.map(chart => chart.id === ref.id ? { ...chart, geometry: valid, revision: chart.revision + 1 } : chart)
  else if (ref.kind === DocDrawingKind.Group) model.drawingState!.groups.find(group => group.id === ref.id)!.frame = valid
  else { const image = documentImageEntries(model).find(image => image.imageId === ref.id)!; setDocumentImageEntry(image, documentImageWithGeometry(image.image, valid)) }
}
function setPlacement(model: DocumentModel, ref: DocumentDrawingRef, placement: DocumentShapePlacement): void {
  if (ref.kind === DocDrawingKind.Shape) model.shapes = model.shapes!.map(shape => shape.id === ref.id ? { ...shape, placement } : shape)
  else if (ref.kind === DocDrawingKind.Chart) model.charts = model.charts!.map(chart => chart.id === ref.id ? { ...chart, placement } : chart)
  else if (ref.kind === DocDrawingKind.Group) model.drawingState!.groups.find(group => group.id === ref.id)!.placement = placement
  else { const image = documentImageEntries(model).find(image => image.imageId === ref.id)!; setDocumentImageEntry(image, { ...image.image, wrappingStyle: placement.wrappingStyle, positionH: placement.positionH, positionV: placement.positionV }) }
}

/** Dissolve one selected level, retaining inner groups as independently placed
 * objects. Each former member keeps the geometry observed on its physical page. */
export function ungroupDocumentDrawings(model: DocumentModel, state: DocumentDrawingState, input: UngroupInput, selection: DocumentSelection, permission: DocumentPermissionContext,
  replaceText: (model: DocumentModel, selection: DocumentSelection, text: string, marks?: RunPatch) => DocumentSelection): DocumentSelection {
  model.drawingState = state
  const graph = indexDrawingState(readDrawingState(state)), snapshots = new Map<string, DrawingAffineGeometry>()
  for (const member of input.members) { const key = drawingRefKey(member.ref); if (snapshots.has(key)) throw new RangeError('取消组合的成员几何重复。'); snapshots.set(key, normalizeDrawingAffineGeometry(member.geometry)) }
  const selected = input.groupIds.map(id => state.groups.find(group => group.id === id)!)
  if (selected.some(group => !group)) throw new RangeError('取消组合的目标已删除。')
  const descendants = drawingDescendants(graph, selected.map(group => ({ kind: 'group' as const, id: group.id }))), leaves = new Set(descendants.filter(ref => ref.kind !== DocDrawingKind.Group).map(drawingRefKey))
  if (snapshots.size !== leaves.size || [...snapshots.keys()].some(key => !leaves.has(key))) throw new RangeError('取消组合的几何必须精确对应当前所有成员。')
  const origins = new Map<string, { x: number; y: number }>()
  for (const origin of input.groupOrigins ?? []) {
    if (!input.groupIds.includes(origin.groupId) || origins.has(origin.groupId) || !Number.isFinite(origin.x) || !Number.isFinite(origin.y)) throw new RangeError('取消组合的物理页原点无效。')
    origins.set(origin.groupId, origin)
  }
  if (input.groupOrigins && origins.size !== selected.length) throw new RangeError('取消组合需要每个目标的真实物理页原点。')
  if (!Number.isFinite(input.pageOrigin.x) || !Number.isFinite(input.pageOrigin.y)) throw new RangeError('取消组合的物理页原点无效。')
  const projected = (ref: DocumentDrawingRef): DrawingAffineGeometry => {
    const known = snapshots.get(drawingRefKey(ref)); if (known) return known
    if (ref.kind !== DocDrawingKind.Group) throw new RangeError('取消组合需要所有当前成员的物理几何。')
    const first = drawingDescendants(graph, [ref]).find(item => item.kind !== DocDrawingKind.Group)
    if (!first) throw new RangeError('内部组合没有真实成员。')
    const leaf = first as DocumentDrawingRef, physical = projected(leaf), local = authorGeometry(model, leaf), group = authorGeometry(model, ref)
    const value = { ...group, matrix: multiplyDrawingAffine(multiplyDrawingAffine(physical.matrix, invertDrawingAffine(local.matrix)), group.matrix) }
    snapshots.set(drawingRefKey(ref), value)
    return value
  }
  // Capture every nested frame before any author geometry changes. A later
  // sibling must not infer its physical transform from an already moved leaf.
  for (const ref of descendants) projected(ref as DocumentDrawingRef)
  let result = selection
  for (const group of selected) {
    // Removing an inner container does not release its children from the
    // surviving outer group's coordinate system or text-flow anchor.
    if (graph.parents.get(drawingRefKey({ kind: 'group', id: group.id })) !== null) continue
    const anchor = group.placement?.anchor, destination = anchor && findDocumentBlock(model, anchor.paragraphId), target = destination && textTargets(model).find(target => (target.cellBlockId ?? target.blockId) === destination.id)
    if (!destination || !target || !anchor) throw new RangeError('取消组合缺少真实文字锚点。')
    const leaves = drawingDescendants(graph, [{ kind: 'group', id: group.id }]).filter(ref => ref.kind !== DocDrawingKind.Group) as DocumentDrawingRef[],
      primary = leaves.find(ref => documentDrawingLeafPlacement(model, ref)?.anchor.runId === anchor.runId), primaryPoint = primary && point(model, primary)
    if (!primaryPoint) throw new RangeError('组合的当前主引用已删除。')
    const children = group.members.map(ref => {
      const member = ref as DocumentDrawingRef, physical = projected(member), refs = member.kind === DocDrawingKind.Group ? drawingDescendants(graph, [member]).filter(item => item.kind !== DocDrawingKind.Group) as DocumentDrawingRef[] : [member],
        childPlacement = member.kind === DocDrawingKind.Group ? state.groups.find(group => group.id === member.id)!.placement : documentDrawingLeafPlacement(model, member),
        owner = member.kind === DocDrawingKind.Group ? refs.find(ref => documentDrawingLeafPlacement(model, ref)?.anchor.runId === childPlacement?.anchor.runId) : member,
        source = owner && point(model, owner)
      if (!owner || !source) throw new RangeError('取消组合缺少内部对象的真实主引用。')
      return { member, physical, owner, source: { ...source, run: cloneModel(source.run) as InlineRun }, childPlacement }
    })
    const originalOffset = primaryPoint.offset, removedBefore = children.filter(child => child.source.paragraph.id === destination.id && child.source.offset < originalOffset).length
    for (const child of children) {
      const source = point(model, child.owner), from = source && textTargets(model).find(target => (target.cellBlockId ?? target.blockId) === source.paragraph.id)
      if (!source || !from) throw new RangeError('取消组合的主引用已变化。')
      const removal = { anchor: { ...from, offset: source.offset }, focus: { ...from, offset: source.offset + 1 } }
      assertDocumentTextSelectionEditable(model, removal)
      assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', permissionTargetsForSelection(model, removal))
      replaceText(model, removal, '')
    }
    let offset = Math.min(runText(findDocumentBlock(model, destination.id)!.runs).length, Math.max(0, originalOffset - removedBefore))
    for (const child of children) {
      const insertion = collapsedSelection({ ...target, offset })
      assertDocumentTextSelectionEditable(model, insertion)
      assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', permissionTargetsForSelection(model, insertion))
      const { id: _oldId, text: _text, ...marks } = child.source.run
      result = replaceText(model, insertion, '\uFFFC', marks)
      const paragraph = findDocumentBlock(model, destination.id)!; let start = 0
      const run = paragraph.runs.find(run => { const at = start; start += run.text.length; return at === offset && run.text === '\uFFFC' })
      if (!run) throw new RangeError('取消组合没有产生独立的真实对象字符。')
      if (child.owner.kind === DocDrawingKind.Shape) setDocumentShapeAtom(run, child.owner.id)
      else if (child.owner.kind === DocDrawingKind.Chart) setDocumentChartAtom(run, child.owner.id)
      else { const atom = documentImageAtom(child.source.run); if (!atom) throw new RangeError('取消组合的图片数据丢失。'); setDocumentImageAtom(run, child.owner.id, atom.image) }
      const oldPlacement = documentDrawingLeafPlacement(model, child.owner)
      if (oldPlacement && child.owner.kind !== DocDrawingKind.Image) setPlacement(model, child.owner, { ...oldPlacement, anchor: { paragraphId: paragraph.id, runId: run.id } })
      for (const nested of state.groups) if (nested.placement?.anchor.paragraphId === child.source.paragraph.id && nested.placement.anchor.runId === child.source.run.id) {
        nested.placement = { ...nested.placement, anchor: { paragraphId: paragraph.id, runId: run.id } }
      }
      const bounds = drawingAffineBounds(child.physical), shift = { a: 1, b: 0, c: 0, d: 1, e: -bounds.left, f: -bounds.top }, origin = origins.get(group.id) ?? input.pageOrigin
      const nested = child.member.kind === DocDrawingKind.Group ? drawingDescendants(graph, [child.member]) as DocumentDrawingRef[] : [child.member]
      for (const ref of nested) { const geometry = projected(ref); setGeometry(model, ref, { ...geometry, matrix: multiplyDrawingAffine(shift, geometry.matrix) }) }
      const placement: DocumentShapePlacement = { ...(child.childPlacement ?? group.placement!), anchor: { paragraphId: paragraph.id, runId: run.id }, wrappingStyle: 'inFrontOfText', positionH: { relativeFrom: 0, posOffset: bounds.left - origin.x }, positionV: { relativeFrom: 0, posOffset: bounds.top - origin.y } }
      setPlacement(model, child.member, placement)
      offset++
    }
  }
  const ids = new Set(input.groupIds), replacements = new Map(selected.map(group => [group.id, group.members]))
  for (const container of [state.rootOrder, ...state.groups.filter(group => !ids.has(group.id)).map(group => group.members)]) container.splice(0, container.length, ...container.flatMap(ref => ref.kind === DocDrawingKind.Group && replacements.has(ref.id) ? replacements.get(ref.id)! : [ref]))
  state.groups = state.groups.filter(group => !ids.has(group.id))
  return result
}
