import type { DocumentModel } from '../../../domain/model'
import type { DocumentLayout, LayoutRect } from '../layout/document-layout-types'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentBlockMoveAllowed, documentBlockMoveEntries, type DocumentMoveBlockCommand } from '../model/document-block-move'

export interface DocumentBlockDropBand extends LayoutRect {
  targetBlockId: string
  before: boolean
  after: boolean
}

/** Geometry is captured once per gesture. Keep page fragments distinct for paginated content. */
export function documentBlockDropBands(model: DocumentModel, layout: Pick<DocumentLayout, 'lines' | 'containers' | 'tableFragments'>,
  sourceId: string, host?: DocumentAuxiliaryBlockHost): DocumentBlockDropBand[] {
  const entries = documentBlockMoveEntries(model, sourceId), source = entries.get(sourceId)
  if (!source) return []
  const bands = new Map<string, DocumentBlockDropBand>()
  function add(id: string, rect: LayoutRect & { page: number; host?: DocumentAuxiliaryBlockHost; clip?: LayoutRect }) {
    const target = entries.get(id)
    if (!source || !target || source === target || !sameDocumentBlockHost(rect.host, host)) return
    const { clip } = rect
    const x = Math.max(rect.x, clip?.x ?? -Infinity), y = Math.max(rect.y, clip?.y ?? -Infinity)
    const right = Math.min(rect.x + rect.width, clip ? clip.x + clip.width : Infinity)
    const bottom = Math.min(rect.y + rect.height, clip ? clip.y + clip.height : Infinity)
    if (right < x || bottom <= y) return
    const key = `${rect.page}:${id}`, prior = bands.get(key)
    if (prior) {
      const left = Math.min(x, prior.x), top = Math.min(y, prior.y)
      prior.width = Math.max(prior.x + prior.width, right) - left
      prior.height = Math.max(prior.y + prior.height, bottom) - top
      prior.x = left; prior.y = top
    } else bands.set(key, { targetBlockId: id, x, y, width: right - x, height: bottom - y,
      before: documentBlockMoveAllowed(source, target, 'before'), after: documentBlockMoveAllowed(source, target, 'after') })
  }
  for (const line of layout.lines) if (!line.repeatedHeader) add(line.target.cellBlockId ?? line.target.blockId, line)
  for (const block of layout.containers ?? []) if (block.kind !== 'columns') add(block.blockId, block)
  for (const table of layout.tableFragments ?? []) add(table.tableId, table)
  return [...bands.values()].sort((a, b) => a.y - b.y || a.x - b.x)
}

export function documentBlockDropAt(bands: readonly DocumentBlockDropBand[], blockId: string, y: number) {
  let nearest: DocumentBlockDropBand | undefined, distance = Infinity
  for (const band of bands) {
    const delta = Math.abs(y - band.y - band.height / 2)
    if (delta < distance) { distance = delta; nearest = band }
  }
  if (!nearest) return undefined
  const position = y < nearest.y + nearest.height / 2 ? 'before' : 'after'
  if (!nearest[position]) return undefined
  const command: DocumentMoveBlockCommand = { id: 'doc.command.move-block', blockId, targetBlockId: nearest.targetBlockId, position }
  return { command, x: nearest.x, y: nearest.y + (position === 'after' ? nearest.height : 0), width: nearest.width }
}
