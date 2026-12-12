import { sameDocumentBlockHost } from '../model/document-block-host'
import type { DocumentLayout, LayoutCell, LayoutRect, LayoutTableFragment } from './document-layout-types'
import { documentTableFragmentColumns, documentTableFragmentRows, documentTablePageBounds, documentTableVisibleRect, type DocumentTableHit } from './document-table-interaction'
import { documentTableTouchKey } from './document-table-touch-slice'
import type { DocumentTableViewport } from './document-table-viewport'
import { documentPageAtPoint } from './document-viewport'

type Point = Pick<LayoutRect, 'x' | 'y'>
const inside = (rect: LayoutRect, point: Point) => rect.width > 0 && rect.height > 0
  && point.x >= rect.x && point.x <= rect.x + rect.width && point.y >= rect.y && point.y <= rect.y + rect.height

function ownsPoint(layout: DocumentLayout, fragment: LayoutTableFragment, point: Point, pageIndex?: number) {
  const page = layout.pages[fragment.page]
  if (!page || page.isParityBlank) return false
  if (pageIndex !== undefined) return pageIndex === fragment.page
  return !!fragment.tableViewportBounds && inside(documentTablePageBounds(page, fragment), point)
}

function ownsCell(fragment: LayoutTableFragment, cell: LayoutCell) {
  return fragment.tableId === cell.tableId && fragment.page === cell.page && fragment.depth === (cell.depth ?? 0)
    && fragment.column === cell.column && fragment.sectionId === cell.sectionId && fragment.sectionFragment === cell.sectionFragment
    && !!fragment.repeatedHeader === !!cell.repeatedHeader && sameDocumentBlockHost(fragment.host, cell.host)
}

/** Mobile hit geometry uses closed bounds. At an internal division the
 * preceding row/column owns the edge, including a repeated header seam.
 * Mobile capture takes the first skeleton, unless a handle owns a specific slice. */
export function hitTestDocumentTableTouch(layout: DocumentLayout, point: Point, key?: string): DocumentTableHit | undefined {
  const page = documentPageAtPoint(layout.pages, point.x, point.y)
  if (page?.isParityBlank) return
  let first: DocumentTableHit | undefined
  for (const fragment of layout.tableFragments ?? []) {
    if (!ownsPoint(layout, fragment, point, page?.index) || !inside(documentTableVisibleRect(fragment), point)) continue
    const cells = layout.pageContent[fragment.page]?.cells ?? layout.cells
    const location = documentTableTouchKey(fragment)
    if (key && location !== key) continue
    if (first && (documentTableTouchKey(first.fragment) !== location || first.fragment.y <= fragment.y)) continue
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
      first = { cell, fragment }
      break
    }
  }
  return first
}

/** Active viewport bands include the modern leading/trailing insets. They
 * capture a table gesture even where content X has no column owner. */
export function documentTableTouchWindowAt(layout: DocumentLayout, point: Point, regions: Iterable<DocumentTableViewport>) {
  const page = documentPageAtPoint(layout.pages, point.x, point.y)
  if (page?.isParityBlank) return
  const windows = new Map<string, DocumentTableViewport>()
  for (const region of regions) {
    if (inside(region.visible ?? region, point)) windows.set(region.key, region)
  }
  if (!windows.size) return
  // Region creation is ordered by depth. Mobile capture instead walks the
  // actual layout, including unscrolled tables between projected windows.
  for (const fragment of layout.tableFragments ?? []) {
    if (!ownsPoint(layout, fragment, point, page?.index)) continue
    const region = windows.get(documentTableTouchKey(fragment))
    if (region) return region
    if (inside(documentTableVisibleRect(fragment), point)) return
  }
}

/** A captured touch can be followed by a synthetic mouse double-click.
 * Leading/trailing window space belongs to the table even without a grid slot. */
export function documentTableTouchDoubleClick(event: { pointerType?: string; sourceCapabilities?: { firesTouchEvents?: boolean } | null },
  layout: DocumentLayout, point: Point, regions: Iterable<DocumentTableViewport>) {
  if (event.pointerType !== 'touch' && !event.sourceCapabilities?.firesTouchEvents) return false
  return !!documentTableTouchWindowAt(layout, point, regions) || !!hitTestDocumentTableTouch(layout, point)
}
