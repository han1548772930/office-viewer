import type { SheetSmartArtData } from '../../domain/sheet-shapes.ts'

/** Derive insertion and movement controls from the same logical tree and
 * depth contract as the author command, including the selected subtree. */
export function sheetSmartArtNodeCapabilities(data: SheetSmartArtData | undefined, nodeId?: string) {
  const node = nodeId ? data?.nodes[nodeId] : undefined, siblings = node?.parentId ? data?.nodes[node.parentId]?.childIds ?? [] : data?.rootNodeIds ?? [], index = node ? siblings.indexOf(node.id) : -1,
    maximum = data?.layout.maxDepth ?? Number.POSITIVE_INFINITY
  const depth = (id: string): number => { let value = data!.nodes[id]!, count = 1; while (value.parentId) { count++; value = data!.nodes[value.parentId]! }; return count }
  const deepest = (id: string): number => Math.max(depth(id), ...data!.nodes[id]!.childIds.map(deepest))
  const level = node ? depth(node.id) : 0, subtree = node ? deepest(node.id) : 0, below = !!node && level + 1 <= maximum
  return {
    canAddAfter: !!data && data.layout.supportsAddAfter !== false && (node ? level <= maximum : !siblings.length),
    canAddAbove: !!node && subtree + 1 <= maximum,
    canAddBelow: below,
    canAddAssistant: below && data?.layout.supportsAssistant === true,
    canPromote: !!node?.parentId,
    canDemote: index > 0 && subtree + 1 <= maximum,
    canMoveUp: index > 0,
    canMoveDown: index >= 0 && index < siblings.length - 1,
    canDelete: !!node,
  }
}
