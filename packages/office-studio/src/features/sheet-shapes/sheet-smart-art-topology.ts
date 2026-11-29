import type { SheetSmartArtData } from '../../domain/sheet-shapes.ts'

type Topology = NonNullable<SheetSmartArtData['topology']>
const logicalKind = (kind: string | undefined) => kind === undefined || ['parOf', 'parentChild', 'parent-child'].includes(kind)
const transitionKind = (kind: string) => ['parentTransition', 'siblingTransition'].includes(kind)
/** Preserve the complete semantic graph while synchronizing the editable
 * node tree. Presentation, transition, namespace programs and custom graph
 * attributes stay attached to their existing IDs whenever their owners live. */
export function synchronizeSheetSmartArtTopology(before: SheetSmartArtData, after: SheetSmartArtData): Topology {
  const previous = before.topology, oldNodes = new Set(Object.keys(before.nodes)), currentNodes = new Set(Object.keys(after.nodes)),
    removed = new Set([...oldNodes].filter(id => !currentNodes.has(id))), points: Topology['points'] = {}, connections: Topology['connections'] = {}, used = new Set([...Object.keys(previous?.points ?? {}), ...Object.keys(previous?.connections ?? {}), ...currentNodes])
  const unique = (prefix: string) => { let index = 1, id = `${prefix}-${index}`; while (used.has(id)) id = `${prefix}-${++index}`; used.add(id); return id }
  let documentId = previous?.pointOrder.find(id => previous.points[id]?.kind === 'document' && !oldNodes.has(id))
  if (!documentId) documentId = unique('smartart-document')
  const oldLogical = Object.values(previous?.connections ?? {}).filter(connection => logicalKind(connection.kind) && oldNodes.has(connection.targetId)
    && (oldNodes.has(connection.sourceId) || previous?.points[connection.sourceId]?.kind === 'document')),
    retiredConnections = new Set(oldLogical.filter(connection => removed.has(connection.targetId)).map(connection => connection.id)),
    removedPoints = new Set(removed)
  for (const point of Object.values(previous?.points ?? {})) if (transitionKind(point.kind) && point.connectionId && retiredConnections.has(point.connectionId)) removedPoints.add(point.id)
  for (const id of previous?.pointOrder ?? []) {
    const point = previous!.points[id]!
    if (!removedPoints.has(id)) Object.defineProperty(points, id, { value: { ...point }, enumerable: true, configurable: true, writable: true })
  }
  if (!Object.hasOwn(points, documentId)) points[documentId] = { id: documentId, kind: 'document', properties: {} }
  for (const node of Object.values(after.nodes)) {
    const point: Topology['points'][string] = { ...(points[node.id] ?? { id: node.id, kind: 'content', properties: {} }), kind: node.role === 'node' ? 'content' : node.role, text: node.text }, old = before.nodes[node.id]
    if (node.formatOverrides !== undefined) point.formatOverrides = { ...node.formatOverrides }
    else if (old?.formatOverrides !== undefined) delete point.formatOverrides
    Object.defineProperty(points, node.id, { value: point, enumerable: true, configurable: true, writable: true })
  }
  const logicalByChild = new Map<string, Topology['connections'][string]>()
  for (const edge of oldLogical) {
    const parentId = before.nodes[edge.targetId]?.parentId, expected = parentId ? edge.sourceId === parentId : previous?.points[edge.sourceId]?.kind === 'document'
    if (expected && !logicalByChild.has(edge.targetId)) logicalByChild.set(edge.targetId, edge)
  }
  const managedLogicalIds = new Set([...logicalByChild.values()].map(edge => edge.id))
  for (const id of previous?.connectionOrder ?? []) {
    const edge = previous!.connections[id]!
    if (!managedLogicalIds.has(id) && Object.hasOwn(points, edge.sourceId) && Object.hasOwn(points, edge.targetId)) Object.defineProperty(connections, id, { value: { ...edge }, enumerable: true, configurable: true, writable: true })
  }
  for (const node of Object.values(after.nodes)) {
    const sourceId = node.parentId ?? documentId, siblings = node.parentId ? after.nodes[node.parentId]!.childIds : after.rootNodeIds,
      old = logicalByChild.get(node.id), id = old?.id ?? unique('smartart-edge'), edge = { ...(old ?? { id, sourceId, targetId: node.id, sourceOrder: 0, targetOrder: 0 }), sourceId, targetId: node.id, sourceOrder: siblings.indexOf(node.id) }
    Object.defineProperty(connections, id, { value: edge, enumerable: true, configurable: true, writable: true })
  }
  const pointOrder = [...(previous?.pointOrder ?? []).filter(id => Object.hasOwn(points, id)), ...Object.keys(points).filter(id => !previous?.pointOrder.includes(id))],
    connectionOrder = [...(previous?.connectionOrder ?? []).filter(id => Object.hasOwn(connections, id)), ...Object.keys(connections).filter(id => !previous?.connectionOrder.includes(id))]
  return { pointOrder, points, connectionOrder, connections }
}
