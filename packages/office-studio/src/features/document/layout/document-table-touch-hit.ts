import { sameDocumentBlockHost } from '../model/document-block-host'
import type { DocumentLayout, LayoutCell, LayoutRect, LayoutTableFragment } from './document-layout-types'
import { documentTableFragmentColumns, documentTableFragmentRows, documentTableVisibleRect, type DocumentTableHit } from './document-table-interaction'
import { documentTableTouchKey } from './document-table-touch-slice'
import { documentPageAtPoint } from './document-viewport'

type Point = Pick<LayoutRect, 'x' | 'y'>
const inside = (rect: LayoutRect, point: Point) => rect.width > 0 && rect.height > 0
  && point.x >= rect.x && point.x <= rect.x + rect.width && point.y >= rect.y && point.y <= rect.y + rect.height

function ownsCell(fragment: LayoutTableFragment, cell: LayoutCell) {
  return fragment.tableId === cell.tableId && fragment.page === cell.page && fragment.depth === (cell.depth ?? 0)
    && fragment.column === cell.column && fragment.sectionId === cell.sectionId && fragment.sectionFragment === cell.sectionFragment
    && !!fragment.repeatedHeader === !!cell.repeatedHeader && sameDocumentBlockHost(fragment.host, cell.host)
}

/** Mobile hit geometry uses closed bounds. At an internal division the
 * preceding row/column owns the edge, including a repeated header seam.
 * Between independent tables, reverse the Canvas cell painting order. */
export function hitTestDocumentTableTouch(layout: DocumentLayout, point: Point, key?: string): DocumentTableHit | undefined {
  const page = documentPageAtPoint(layout.pages, point.x, point.y)
  if (!page || page.isParityBlank) return
  const cells = layout.pageContent[page.index]?.cells ?? layout.cells
  const owners = new Map<string, DocumentTableHit & { order: number }>()
  for (const fragment of layout.tableFragments ?? []) {
    if (fragment.page !== page.index || !inside(documentTableVisibleRect(fragment), point)) continue
    const location = documentTableTouchKey(fragment)
    if (key && location !== key) continue
    const previous = owners.get(location)
    if (previous && previous.fragment.y <= fragment.y) continue
    const row = documentTableFragmentRows(fragment).find(item => point.y >= item.visibleTop && point.y <= item.visibleBottom)
    const column = documentTableFragmentColumns(fragment).find(item => point.x >= item.start && point.x <= item.end)
    if (!row || !column) continue
    // Use the logical grid coordinate first. A merged owner may begin above
    // this page, or to the left of the physically touched column.
    for (let order = cells.length - 1; order >= 0; order--) {
      const cell = cells[order]!
      if (!cell.cellId || cell.row === undefined || cell.columnIndex === undefined || !ownsCell(fragment, cell)
        || cell.row > row.row || cell.row + (cell.rowSpan ?? 1) <= row.row
        || cell.columnIndex > column.column || cell.columnIndex + (cell.colSpan ?? 1) <= column.column
        || !inside(documentTableVisibleRect(cell), point)) continue
      owners.set(location, { cell, fragment, order })
      break
    }
  }
  const top = [...owners.values()].sort((a, b) => b.fragment.depth - a.fragment.depth
    || a.cell.width * a.cell.height - b.cell.width * b.cell.height || b.order - a.order)[0]
  if (top) return { cell: top.cell, fragment: top.fragment }
}
