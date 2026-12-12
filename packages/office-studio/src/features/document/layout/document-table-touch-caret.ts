import { caretRect, hitTestDocumentLine, lineForPoint } from './document-layout'
import type { DocumentLayout, LayoutLine, LayoutRect } from './document-layout-types'
import { documentTableVisibleRect, type DocumentTableHit } from './document-table-interaction'
import { documentTableVisibleContent, intersectTableRect } from './document-table-measurement'

/** Follow the table-local nearest-node search for a non-strict second tap.
 * Only a real text target in this physical owner can take the input focus. */
export function documentTableTouchCaret(layout: DocumentLayout, hit: DocumentTableHit, point: Pick<LayoutRect, 'x' | 'y'>) {
  const { cell, fragment } = hit, { x, y } = point
  if (!cell.cellId || cell.repeatedHeader || fragment.repeatedHeader || layout.pages[fragment.page]?.isParityBlank) return
  const bounds = intersectTableRect(documentTableVisibleRect(cell), documentTableVisibleRect(fragment))
  if (x < bounds.x || x >= bounds.x + bounds.width || y < bounds.y || y >= bounds.y + bounds.height) return
  let nearest: LayoutLine | undefined, rank = -1, vertical = Infinity, horizontal = Infinity
  for (const line of layout.pageContent[fragment.page]?.lines ?? layout.lines) {
    if (line.page !== fragment.page || line.column !== fragment.column || line.sectionFragment !== fragment.sectionFragment
      || line.sectionId !== fragment.sectionId || line.tableCellId !== cell.cellId || line.repeatedHeader || line.embedded) continue
    const area = intersectTableRect(documentTableVisibleContent(line), bounds)
    if (area.width <= 0 || area.height <= 0) continue
    const band = y >= area.y && y <= area.y + area.height
    let exact = false, dx = Infinity
    for (const glyph of line.glyphs) {
      if (glyph.end <= glyph.offset || glyph.x + glyph.width < area.x || glyph.x > area.x + area.width) continue
      if (band && x >= area.x && x <= area.x + area.width && x >= glyph.x && x <= glyph.x + glyph.width) exact = true
      dx = Math.min(dx, Math.abs(x - (glyph.x + glyph.width)))
    }
    if (dx === Infinity) {
      if (line.start !== line.end) continue
      dx = Math.abs(x - line.x)
    }
    const priority = exact ? 2 : band ? 1 : 0, dy = band ? 0 : Math.abs(y - (line.y + line.height))
    if (priority > rank || priority === rank && (dy < vertical || dy === vertical && dx < horizontal)) {
      nearest = line
      rank = priority
      vertical = dy
      horizontal = dx
      if (exact) break
    }
  }
  if (!nearest) return
  const caret = hitTestDocumentLine(nearest, x), resolved = lineForPoint(layout, caret)
  // A wrapped offset may resolve to the following line. Never let that
  // boundary or a stale page hint redirect input to another physical cell.
  if (!resolved || resolved.repeatedHeader || resolved.tableCellId !== cell.cellId || resolved.page !== fragment.page
    || resolved.column !== fragment.column || resolved.sectionFragment !== fragment.sectionFragment) return
  const rect = caretRect(layout, caret), visible = rect && intersectTableRect(rect, bounds)
  if (visible && visible.width > 0 && visible.height > 0) return caret
}
