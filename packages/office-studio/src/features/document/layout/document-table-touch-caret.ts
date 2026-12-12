import { sameDocumentBlockHost } from '../model/document-block-host'
import { caretRect, hitTestDocumentLine, lineForPoint } from './document-layout'
import type { DocumentLayout, LayoutLine, LayoutRect } from './document-layout-types'
import { documentTablePageBounds, documentTableVisibleRect, type DocumentTableHit } from './document-table-interaction'
import { nearestDocumentTableText } from './document-table-text-hit'
import { intersectTableRect } from './document-table-measurement'

type Point = Pick<LayoutRect, 'x' | 'y'>

function resolveVisibleCaret(layout: DocumentLayout, line: LayoutLine, bounds: LayoutRect, x: number, y: number) {
  const caret = hitTestDocumentLine(line, x, y), resolved = lineForPoint(layout, caret)
  if (!resolved || resolved.repeatedHeader || resolved.tableCellId !== line.tableCellId || resolved.page !== line.page
    || resolved.column !== line.column || resolved.sectionId !== line.sectionId || resolved.sectionFragment !== line.sectionFragment
    || !sameDocumentBlockHost(resolved.host, line.host)) return
  const rect = caretRect(layout, caret), visible = rect && intersectTableRect(rect, bounds)
  if (visible && visible.width > 0 && visible.height > 0) return caret
}

/** The cell-only path is also used without mobile capture. Closed edges
 * apply only when the mobile controller has already resolved their owner. */
export function documentTableTouchCaret(layout: DocumentLayout, hit: DocumentTableHit, point: Point, mobile = false) {
  const { cell, fragment } = hit, { x, y } = point
  const page = layout.pages[fragment.page]
  if (!cell.cellId || !page || page.isParityBlank || cell.page !== fragment.page || cell.tableId !== fragment.tableId) return
  const bounds = intersectTableRect(intersectTableRect(documentTableVisibleRect(cell), documentTableVisibleRect(fragment)), documentTablePageBounds(page, fragment))
  if (bounds.width <= 0 || bounds.height <= 0 || x < bounds.x || y < bounds.y
    || x > bounds.x + bounds.width || y > bounds.y + bounds.height
    || !mobile && (x === bounds.x + bounds.width || y === bounds.y + bounds.height)) return
  const lines = (layout.pageContent[fragment.page]?.lines ?? layout.lines).filter(line => line.page === fragment.page
    && sameDocumentBlockHost(line.host, fragment.host))
  if (!cell.repeatedHeader && !fragment.repeatedHeader) {
    const local = nearestDocumentTableText(lines.filter(line => line.column === fragment.column && line.sectionFragment === fragment.sectionFragment
      && line.sectionId === fragment.sectionId && line.tableCellId === cell.cellId), bounds, point)
    if (local) return resolveVisibleCaret(layout, local, bounds, x, y)
  }
  if (!mobile) return
  // Non-strict skeleton lookup retains the surrounding segment cache after
  // skipping repeated rows. Restrict it to the current physical page and host.
  const parent = nearestDocumentTableText(lines.filter(line => line.tableCellId === undefined), page, point)
  if (parent) return resolveVisibleCaret(layout, parent, page, x, y)
}
