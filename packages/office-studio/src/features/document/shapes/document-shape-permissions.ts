import type { DocumentModel } from '../../../domain/model'
import type { DocumentDrawingRef } from '../../../domain/document-shapes'
import { drawingDescendants, drawingRefKey, indexDrawingState, readDrawingState } from '../../drawing-groups/drawing-group-model'
import { documentImageEntries } from '../images/document-image-model'
import { documentStoredBlockHosts } from '../model/document-block-host'
import { permissionTargetsForBlock, type DocumentPermissionTarget } from '../permissions/document-permissions'
import {documentChartPermissionTargets} from '../charts/document-chart-model'

const unique = (targets: readonly DocumentPermissionTarget[]) => [...new Map(targets.map(target => [`${target.scope}:${target.id}`, target])).values()]
export function documentShapePermissionTargets(model: DocumentModel, shapeId: string): DocumentPermissionTarget[] {
  const shape = model.shapes?.find(shape => shape.id === shapeId)
  return unique([{ scope: 'entity', id: shapeId }, ...(shape ? permissionTargetsForBlock(model, shape.placement.anchor.paragraphId) : [])])
}
function drawingTargets(model: DocumentModel, ref: DocumentDrawingRef): DocumentPermissionTarget[] {
  if (ref.kind === 'shape') return documentShapePermissionTargets(model, ref.id)
  if(ref.kind==='chart')return documentChartPermissionTargets(model,ref.id)
  const targets: DocumentPermissionTarget[] = [{ scope: 'entity', id: ref.id }]
  if (ref.kind === 'image') {
    const entry = documentImageEntries(model).find(entry => entry.imageId === ref.id)
      ?? documentStoredBlockHosts(model).flatMap(owner => documentImageEntries({ blocks: owner.blocks })).find(entry => entry.imageId === ref.id)
    if (entry) targets.push(...permissionTargetsForBlock(model, entry.block.id))
  }
  return targets
}
/** Paint/text/relations are author changes even if no ordinary paragraph text
 * changed. Group changes include their former and current actual descendants. */
export function documentShapeMutationPermissionTargets(before: DocumentModel, after: DocumentModel): DocumentPermissionTarget[] {
  const result: DocumentPermissionTarget[] = [], previous = new Map((before.shapes ?? []).map(shape => [shape.id, shape])), current = new Map((after.shapes ?? []).map(shape => [shape.id, shape]))
  for (const id of new Set([...previous.keys(), ...current.keys()])) if (JSON.stringify(previous.get(id)) !== JSON.stringify(current.get(id))) {
    if (previous.has(id)) result.push(...documentShapePermissionTargets(before, id))
    if (current.has(id)) result.push(...documentShapePermissionTargets(after, id))
  }
  const previousCharts=new Map((before.charts??[]).map(chart=>[chart.id,chart])),currentCharts=new Map((after.charts??[]).map(chart=>[chart.id,chart]))
  for(const id of new Set([...previousCharts.keys(),...currentCharts.keys()]))if(JSON.stringify(previousCharts.get(id))!==JSON.stringify(currentCharts.get(id))){if(previousCharts.has(id))result.push(...documentChartPermissionTargets(before,id));if(currentCharts.has(id))result.push(...documentChartPermissionTargets(after,id))}
  if (JSON.stringify(before.drawingState) === JSON.stringify(after.drawingState)) return unique(result)
  const oldState = before.drawingState && readDrawingState(before.drawingState), newState = after.drawingState && readDrawingState(after.drawingState)
  const oldGraph = oldState && indexDrawingState(oldState), newGraph = newState && indexDrawingState(newState)
  const oldGroups = new Map(oldState?.groups.map(group => [group.id, group])), newGroups = new Map(newState?.groups.map(group => [group.id, group]))
  const changed = new Set<string>()
  for (const id of new Set([...oldGroups.keys(), ...newGroups.keys()])) if (JSON.stringify(oldGroups.get(id)) !== JSON.stringify(newGroups.get(id))) changed.add('group:' + id)
  const oldOrder = new Map(oldState?.rootOrder.map((ref, index) => [drawingRefKey(ref), index])), newOrder = new Map(newState?.rootOrder.map((ref, index) => [drawingRefKey(ref), index]))
  for (const key of new Set([...oldOrder.keys(), ...newOrder.keys()])) if (oldOrder.get(key) !== newOrder.get(key)) changed.add(key)
  for (const [model, graph] of [[before, oldGraph], [after, newGraph]] as const) {
    if (!graph) continue
    for (const key of changed) {
      const ref = graph.refs.get(key)
      if (!ref) continue
      for (const descendant of drawingDescendants(graph, [ref])) {
        if (!['image','shape','chart','group'].includes(descendant.kind)) throw new TypeError('文档绘图含有工作表专有对象。')
        result.push(...drawingTargets(model, { kind: descendant.kind as DocumentDrawingRef['kind'], id: descendant.id }))
      }
    }
  }
  return unique(result)
}
