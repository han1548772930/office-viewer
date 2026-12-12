import type { DrawCommand, RenderRect } from '../../../rendering/contracts'
import { intersectRect } from '../../../rendering/geometry'
import type { DocumentTableBorder, DocumentTableBorderSide } from '../model/document-model'
import { documentTableInkWidth, documentTableFrameCandidate, type DocumentTableFrame } from '../layout/document-table-spacing'
import type { LayoutCell, LayoutTableFragment } from '../layout/document-layout-types'

type EdgeRun = { start: number; end: number }
type LeadingEdges = Partial<Record<'top' | 'left', EdgeRun[]>>

/** Determine the parts of each leading edge not already painted by its
 * physical neighbour. Coordinates belong to one projected page, in document
 * units. A partial neighbour must not hide an omitted column's exposed edge. */
export function documentTableExposedEdges(cells: readonly LayoutCell[]): Map<LayoutCell, LeadingEdges> {
  const output = new Map<LayoutCell, LeadingEdges>()
  for (const side of ['top', 'left'] as const) {
    const horizontal = side === 'top'
    const groups = new Map<string, { leading: EdgeRun[]; trailing: EdgeRun[]; cells: LayoutCell[] }>()
    for (const cell of cells) {
      if (cell.spacingInsets || !cell.tableId || cell.width <= 0 || cell.height <= 0) continue
      const key = JSON.stringify([cell.page, cell.tableId, cell.depth, cell.host])
      const start = horizontal ? cell.x : cell.y, end = start + (horizontal ? cell.width : cell.height)
      const fixed = horizontal ? cell.y : cell.x
      const group = (at: number) => {
        const id = `${key}:${Math.round(at * 1e6)}`
        let value = groups.get(id)
        if (!value) { value = { leading: [], trailing: [], cells: [] }; groups.set(id, value) }
        return value
      }
      const leading = group(fixed)
      leading.leading.push({ start, end })
      leading.cells.push(cell)
      if (!horizontal || !cell.continuedAfter) group(fixed + (horizontal ? cell.height : cell.width)).trailing.push({ start, end })
    }
    for (const group of groups.values()) {
      if (!group.trailing.length || !group.leading.length) continue
      group.trailing.sort((a, b) => a.start - b.start)
      const ordered = group.leading.map((run, index) => ({ ...run, cell: group.cells[index]! })).sort((a, b) => a.start - b.start)
      let cursor = 0
      for (const { start, end, cell } of ordered) {
        if (horizontal && cell.continuationTop) continue
        const runs: EdgeRun[] = []
        let left = start
        while (cursor < group.trailing.length && group.trailing[cursor]!.end <= start) cursor++
        for (let i = cursor; i < group.trailing.length && left < end; i++) {
          const above = group.trailing[i]!
          if (above.start >= end) break
          if (above.start > left) runs.push({ start: left - start, end: above.start - start })
          left = Math.max(left, above.end)
        }
        if (left <= start) continue
        if (left < end) runs.push({ start: left - start, end: end - start })
        const edges = output.get(cell) ?? {}
        edges[side] = runs
        output.set(cell, edges)
      }
    }
  }
  return output
}

/** Both renderer backends receive the same resolved cell edges and clipping. */
export function appendDocumentTableCell(commands: DrawCommand[], cell: LayoutCell, rectangle: RenderRect, page: RenderRect, scale: number,
  parentClip?: RenderRect, snapBorders = false, exposed?: LeadingEdges, edges: DrawCommand[] = commands): void {
  const clip = parentClip ? intersectRect(page, parentClip) : page
  if (clip.width <= 0 || clip.height <= 0 || !Number.isFinite(scale) || scale <= 0) return
  commands.push({ kind: 'rect', ...rectangle, fill: cell.fill, clip })
  const inset = cell.spacingInsets
  if (inset) rectangle = innerRectangle(rectangle, inset, scale)
  appendEdges(edges, rectangle, clip, scale, snapBorders, cell, inset ? undefined : exposed)
}

function innerRectangle(rectangle: RenderRect, inset: Record<DocumentTableBorderSide, number>, scale: number): RenderRect {
  const x = rectangle.x + Math.min(rectangle.width, inset.left * scale)
  const y = rectangle.y + Math.min(rectangle.height, inset.top * scale)
  return { x, y, width: Math.max(0, rectangle.x + rectangle.width - x - inset.right * scale),
    height: Math.max(0, rectangle.y + rectangle.height - y - inset.bottom * scale) }
}

interface SpacedFrame extends RenderRect {
  fragment: LayoutTableFragment
  borders: DocumentTableFrame
}

/** The header and the body are separate slices for interaction. Paint each
 * through its own viewport clip, with the same outer rectangle and dash phase. */
export function documentTableSpacedFrames(fragments: readonly LayoutTableFragment[]): SpacedFrame[] {
  const frames: SpacedFrame[] = []
  const waiting = new Map<string, SpacedFrame>()
  for (const fragment of fragments) {
    if (!fragment.rows[0]?.spacingFrame) continue
    const borders: DocumentTableFrame = {}
    let started = false
    for (const row of fragment.rows) {
      if (row.y >= fragment.y + fragment.height - (fragment.gridInsetBottom ?? 0) - 1e-6) break
      if (!row.spacingFrame || row.y + row.height <= fragment.y + (fragment.gridInsetTop ?? 0) + 1e-6) continue
      if (!started) documentTableFrameCandidate(borders, 'top', row.spacingFrame.top)
      started = true
      delete borders.bottom
      documentTableFrameCandidate(borders, 'bottom', row.spacingFrame.bottom)
      documentTableFrameCandidate(borders, 'left', row.spacingFrame.left)
      documentTableFrameCandidate(borders, 'right', row.spacingFrame.right)
    }
    if (!started) continue
    const { x, y, width, height, page, tableId, host, depth, column } = fragment
    const frame = { fragment, x, y, width, height, borders }
    const key = JSON.stringify([page, tableId, host, depth, column, x, width])
    if (fragment.repeatedHeader) waiting.set(key, frame)
    else {
      const header = waiting.get(key)
      if (header && Math.abs(header.y + header.height - y) <= 1e-6) {
        delete borders.top
        documentTableFrameCandidate(borders, 'top', header.borders.top)
        for (const side of ['left', 'right'] as const) documentTableFrameCandidate(borders, side, header.borders[side])
        frame.y = header.y
        frame.height += header.height
        header.height = frame.height
        header.borders = borders
      }
      waiting.delete(key)
    }
    frames.push(frame)
  }
  return frames
}

export function appendDocumentTableFrame(edges: DrawCommand[], frame: SpacedFrame, rectangle: RenderRect, slice: RenderRect,
  bounds: RenderRect, scale: number, snapBorders: boolean): void {
  const clip = intersectRect(bounds, slice)
  if (clip.width <= 0 || clip.height <= 0 || scale <= 0) return
  const half = (side: DocumentTableBorderSide) => documentTableInkWidth(frame.borders[side]) / 2
  const inner = innerRectangle(rectangle, { top: half('top'), bottom: half('bottom'), left: half('left'), right: half('right') }, scale)
  appendEdges(edges, inner, clip, scale, snapBorders, { borders: frame.borders }, undefined, true)
}

function appendEdges(edges: DrawCommand[], rectangle: RenderRect, clip: RenderRect, scale: number, snapBorders: boolean,
  cell: Pick<LayoutCell, 'continuedBefore' | 'continuedAfter' | 'continuationTop' | 'continuationSides'> & { borders?: DocumentTableFrame },
  exposed?: LeadingEdges, frame = false): void {
  const fallback: DocumentTableBorder = { width: 1, color: '#aab3bf', style: 'solid' }
  const edge = (side: DocumentTableBorderSide, x1: number, y1: number, x2: number, y2: number, override?: DocumentTableBorder) => {
    if (side === 'top' && cell.continuedBefore && !cell.continuationTop || side === 'bottom' && cell.continuedAfter) return
    const authorBorder = override ?? (side === 'top' && cell.continuationTop ? cell.continuationTop : cell.borders?.[side]), border = authorBorder ?? fallback
    if (frame && !authorBorder) return
    if (border.width <= 0 || border.color === 'transparent') return
    const strokePlacement = snapBorders ? { pixelSnap: true } : undefined
    const width = border.width * scale
    if (border.style === 'solid') { edges.push({ kind: 'line', x1, y1, x2, y2, color: border.color, width, clip, ...strokePlacement }); return }
    const horizontal = Math.abs(y2 - y1) < 1e-6, start = horizontal ? x1 : y1, end = horizontal ? x2 : y2
    // Univer 1.6.3 setDocsBorderDash uses equal painted and clear lengths.
    // Preserve phase from the original edge when the viewport clips its start.
    const length = Math.max(0, end - start), segment = (border.style === 'dot' ? 2 : 6) * scale
    const period = segment * 2
    const visibleStart = Math.max(start, horizontal ? clip.x : clip.y), visibleEnd = Math.min(end, horizontal ? clip.x + clip.width : clip.y + clip.height)
    if (visibleEnd <= visibleStart || !Number.isFinite(period) || period <= 0) return
    const first = Math.max(0, Math.floor((visibleStart - start) / period))
    for (let index = first; Number.isSafeInteger(index) && index * period < length && start + index * period < visibleEnd; index++) {
      const from = start + index * period, to = Math.min(end, from + segment)
      edges.push({ kind: 'line', x1: horizontal ? from : x1, y1: horizontal ? y1 : from,
        x2: horizontal ? to : x2, y2: horizontal ? y2 : to, color: border.color, width, clip, ...strokePlacement })
    }
  }
  if (exposed?.top) {
    for (const run of exposed.top) edge('top', rectangle.x + run.start * scale, rectangle.y, rectangle.x + run.end * scale, rectangle.y)
  } else edge('top', rectangle.x, rectangle.y, rectangle.x + rectangle.width, rectangle.y)
  const right = rectangle.x + rectangle.width
  if (cell.continuationSides?.length) {
    for (const run of cell.continuationSides) edge('right', right, rectangle.y + run.start * scale, right, rectangle.y + run.end * scale, run.right)
  } else edge('right', right, rectangle.y, right, rectangle.y + rectangle.height)
  edge('bottom', rectangle.x, rectangle.y + rectangle.height, rectangle.x + rectangle.width, rectangle.y + rectangle.height)
  if (exposed?.left) {
    for (const run of exposed.left) edge('left', rectangle.x, rectangle.y + run.start * scale, rectangle.x, rectangle.y + run.end * scale)
  } else if (cell.continuationSides?.length) {
    for (const run of cell.continuationSides) edge('left', rectangle.x, rectangle.y + run.start * scale, rectangle.x, rectangle.y + run.end * scale)
  } else edge('left', rectangle.x, rectangle.y, rectangle.x, rectangle.y + rectangle.height)
}
