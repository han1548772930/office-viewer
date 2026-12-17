import { SheetAxes } from '../../domain/sheet-axis-structure.ts'
import type { OutlineAxis, SheetOutlineState } from '../../domain/model.ts'
import { buildSheetOutlineTree, getSheetOutlineHiddenSpans, validateSheetOutlineState } from './sheet-outline.ts'
import type { SheetOutlineTreeNode } from './sheet-outline-types.ts'

export interface SheetOutlineViewModel extends SheetOutlineTreeNode {
  /** Tree children carry structural metadata; the returned array carries each
   * visible node's viewport anchors and ancestor visibility. */
  children: SheetOutlineTreeNode[]
  /** Adjacent summary cell; null when the boundary has no summary cell. */
  anchor: number | null
  /** Detail boundary remains usable for a whole-axis collapsed group. */
  anchorBoundary: number
  summaryAtStart: boolean
  hiddenByAncestor: boolean
}
export function getSheetOutlineViewModels(state: SheetOutlineState, axis: OutlineAxis, count: number, includeHidden = false): SheetOutlineViewModel[] {
  const roots = buildSheetOutlineTree(state, axis), result: SheetOutlineViewModel[] = []
  getSheetOutlineHiddenSpans(state, axis, count) // Validate this axis against the actual viewport extent.
  const summaryAtStart = axis === SheetAxes.Row ? state.summaryAbove : state.summaryLeft
  function visit(node: SheetOutlineTreeNode, collapsedAncestors: readonly SheetOutlineTreeNode[]): void {
    const ancestorCollapsed = collapsedAncestors.some(parent => parent.start !== node.start || parent.end !== node.end)
    const rawAnchor = summaryAtStart ? node.start - 1 : node.end + 1
    const view: SheetOutlineViewModel = { ...node, anchor: rawAnchor < 0 || rawAnchor >= count ? null : rawAnchor,
      anchorBoundary: summaryAtStart ? node.start : node.end + 1, summaryAtStart, hiddenByAncestor: ancestorCollapsed }
    if (includeHidden || !ancestorCollapsed) result.push(view)
    const ancestors = node.collapsed ? [...collapsedAncestors, node] : collapsedAncestors
    for (const child of node.children) visit(child, ancestors)
  }
  roots.forEach(root => visit(root, []))
  return result
}
/** The public Office level API retains its explicit expand-all level. */
export function getSheetOutlineLevelControls(state: SheetOutlineState, axis: OutlineAxis): Array<{ axis: OutlineAxis; level: number; active: boolean }> {
  validateSheetOutlineState(state)
  const nodes: SheetOutlineTreeNode[] = []
  function collect(node: SheetOutlineTreeNode): void { nodes.push(node); node.children.forEach(collect) }
  buildSheetOutlineTree(state, axis).forEach(collect)
  const depth = nodes.reduce((max, node) => Math.max(max, node.depth), 0)
  if (!depth) return []
  const rangeDepths = new Map<string, number>()
  for (const node of nodes) {
    const key = `${node.start}:${node.end}`; rangeDepths.set(key, Math.max(rangeDepths.get(key) ?? 0, node.depth))
  }
  return Array.from({ length: depth + 1 }, (_, index) => ({ axis, level: index + 1,
    active: nodes.every(node => node.collapsed === (rangeDepths.get(`${node.start}:${node.end}`)! >= index + 1)) }))
}

/** The desktop gutter has one button per depth. A second press with any folded
 * group restores this axis. Translate that gesture to the atomic Office command. */
export function sheetOutlineCanvasLevels(state: SheetOutlineState, axis: OutlineAxis) {
  return getSheetOutlineLevelControls(state, axis).slice(0, -1)
}
export function sheetOutlineCanvasCommandLevel(state: SheetOutlineState, axis: OutlineAxis, level: number): number | undefined {
  const buttons = sheetOutlineCanvasLevels(state, axis)
  if (!buttons.some(button => button.level === level)) return
  return state.groups.some(group => group.axis === axis && group.collapsed) ? buttons.length + 1 : level
}

/** A protected detail disables levels up to its depth. An atomic unfold also
 * needs permission for every folded group, including ones hidden under a parent. */
export function sheetOutlineBlockedDepth(state: SheetOutlineState, axis: OutlineAxis,
  editable: (group: SheetOutlineTreeNode) => boolean): number {
  let depth = 0
  function visit(node: SheetOutlineTreeNode) {
    if (!editable(node)) depth = node.collapsed ? Infinity : Math.max(depth, node.depth)
    node.children.forEach(visit)
  }
  buildSheetOutlineTree(state, axis).forEach(visit)
  return depth
}
