import { sameDocumentBlockHost } from '../model/document-block-host'
import type { DocumentLayout, LayoutRect, LayoutTableFragment } from './document-layout-types'
import { documentPageAtPoint } from './document-viewport'
import { documentTableVisibleRect } from './document-table-interaction'

interface ParagraphBand extends LayoutRect {
  blockId: string
  page: number
  host: LayoutTableFragment['host']
  order: number
}

/** The document event service builds paragraph rectangles by page and column.
 * Lines within cells have their own map and are not document drop targets. */
export function documentTableDropBands(layout: DocumentLayout) {
  const groups = new Map<string, ParagraphBand>()
  for (const line of layout.lines) {
    const page = layout.pages[line.page]
    if (!page || page.isParityBlank || line.tableCellId || line.target.row !== undefined || line.target.cellBlockId || line.repeatedHeader) continue
    const column = page.sections.find(section => section.sectionId === line.sectionId && section.fragment === line.sectionFragment)
      ?.columns.find(item => item.index === line.column)
    const frame = line.host ? line.clip ?? page.content : column ?? page.content
    const rect = documentTableVisibleRect({ x: frame.x, width: frame.width, y: line.y, height: line.height, clip: line.clip })
    if (rect.height <= 0 || rect.width <= 0) continue
    const blockId = line.target.blockId
    const id = JSON.stringify([line.host, blockId, line.page, line.sectionId, line.sectionFragment, line.column])
    const previous = groups.get(id)
    if (previous) {
      const bottom = Math.max(previous.y + previous.height, rect.y + rect.height)
      previous.y = Math.min(previous.y, rect.y)
      previous.height = bottom - previous.y
    } else groups.set(id, { ...rect, blockId, host: line.host, page: line.page, order: groups.size })
  }
  return [...groups.values()].sort((a, b) => a.y - b.y || a.order - b.order)
}

export function documentTableParagraphDrop(layout: DocumentLayout, bands: readonly ParagraphBand[],
  source: LayoutTableFragment, point: Pick<LayoutRect, 'x' | 'y'>) {
  const page = layout.pageLayoutType === 'horizontal' ? documentPageAtPoint(layout.pages, point.x, point.y)?.index : undefined
  let target: ParagraphBand | undefined
  let position: 'before' | 'after' = 'after'
  for (const band of bands) {
    if (band.blockId === source.tableId || !sameDocumentBlockHost(band.host, source.host)
      || page !== undefined && band.page !== page) continue
    target = band
    if (point.y <= band.y + band.height / 2) { position = 'before'; break }
  }
  if (!target) return
  const y = position === 'before' ? target.y : target.y + target.height
  return { targetBlockId: target.blockId, position, guide: { x1: target.x, x2: target.x + target.width, y1: y, y2: y } }
}
