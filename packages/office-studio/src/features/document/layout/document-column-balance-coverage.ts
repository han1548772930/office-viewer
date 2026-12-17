import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock } from '../../../domain/model'
import { tableForBlock, targetKey } from '../model/document-model'
import { isDocumentTextBlock, visitDocumentBlocks } from '../model/document-structural-blocks'
import type { DocumentLayout, LayoutFlowLocation } from './document-layout-types'
import type { DocumentParagraphContinuation } from './document-paragraph-layout'
import { documentTableReflowRows, type DocumentTableContinuation } from './document-table-reflow'

type Fragment = Pick<DocumentLayout, 'lines' | 'cells' | 'images' | 'dividers' | 'containers' | 'tableFragments'>
type Positioned = Partial<LayoutFlowLocation> & { page: number }

export interface DocumentColumnBalanceReplay {
  blocks: DocumentBlock[]
  continuation?: DocumentParagraphContinuation
  tableContinuation?: DocumentTableContinuation
}

export function columnBalanceFragment(layout: Fragment, belongs: (item: Positioned) => boolean): Fragment {
  return { lines: layout.lines.filter(belongs), cells: layout.cells.filter(belongs), images: layout.images.filter(belongs),
    dividers: layout.dividers.filter(belongs), containers: layout.containers?.filter(belongs), tableFragments: layout.tableFragments?.filter(belongs) }
}

const items = (layout: Fragment) => [...layout.lines, ...layout.cells, ...layout.images, ...layout.dividers, ...(layout.containers ?? []), ...(layout.tableFragments ?? [])]

/** Resolve every child, cell and drawing back to the existing top-level source owner. */
export function columnBalanceReplay(layout: Fragment, source: readonly DocumentBlock[], belongs: (item: Positioned) => boolean): DocumentColumnBalanceReplay | undefined {
  const owners = new Map<string, number>()
  source.forEach((block, index) => visitDocumentBlocks([block], child => {
    owners.set(child.id, index)
    const table = tableForBlock(child)
    if (table) for (const row of table.rows) { owners.set(row.id, index); for (const cell of row.cells) owners.set(cell.id, index) }
  }))
  const owner = (item: ReturnType<typeof items>[number]): number | undefined => {
    if ('target' in item) return owners.get(item.target.cellBlockId ?? item.target.blockId)
    if ('anchor' in item && item.anchor) return owners.get(item.anchor.target.cellBlockId ?? item.anchor.target.blockId)
    if ('blockId' in item && item.blockId !== undefined) return owners.get(item.blockId)
    if ('tableId' in item) return owners.get(item.tableId)
    return undefined
  }
  const current = items(layout).filter(belongs)
  if (!current.length) return undefined
  let start = source.length
  for (const item of current) { const index = owner(item); if (index === undefined) return undefined; start = Math.min(start, index) }
  const blocks = source.slice(start), first = blocks[0]
  if (!first || blocks.some(block => ['pageBreak', 'columnBreak', 'sectionBreak'].includes(block.type))) return undefined
  // A source cursor carries each cell's unplaced suffix, including a final
  // split row or merged owner begun on earlier physical pages.
  if (!isDocumentTextBlock(first) && items(layout).some(item => owner(item) === start && !belongs(item))) {
    if (first.type !== DocBlockType.Table) return undefined
    const fragment = layout.tableFragments?.find(table => belongs(table) && table.tableId === first.id && table.depth === 0 && !table.repeatedHeader)
    if (fragment?.sourceContinuation) return { blocks, tableContinuation: fragment.sourceContinuation }
    const row = fragment?.rows.find(row => Math.abs(row.y - fragment.y) <= 1e-6)
    const table = tableForBlock(first)
    if (!row || table?.rows[row.row]?.id !== row.id || !documentTableReflowRows(first).includes(row.row)) return undefined
    return { blocks, tableContinuation: { row: row.row, rowId: row.id } }
  }
  const line = layout.lines.find(line => belongs(line) && line.target.blockId === first.id && !line.target.cellBlockId)
  if (!isDocumentTextBlock(first)) return { blocks }
  if (!line) return undefined
  return { blocks, continuation: { offset: line.start, lineIndex: layout.lines.filter(candidate => candidate.target.blockId === first.id
    && !candidate.target.cellBlockId && !belongs(candidate)).length,
    ...(line.paragraphSpaceBefore === undefined ? {} : { spaceBefore: line.paragraphSpaceBefore }) } }
}

/** Reflow may change fragment counts and dimensions, but cannot lose source
 * text, styles, object anchors, cells, rows, drawings or decorated owners. */
export function sameColumnBalanceCoverage(before: Fragment, after: Fragment): boolean {
  const text = (layout: Fragment) => {
    const result = new Map<string, { start: number; end: number; glyphs: string[] }>()
    for (const line of layout.lines.filter(line => !line.repeatedHeader)) {
      const id = targetKey(line.target), prior = result.get(id)
      const glyphs = line.glyphs.map(glyph => JSON.stringify([glyph.offset, glyph.end, glyph.text, glyph.font, glyph.note, glyph.imageAtom?.imageId, !!glyph.latex, glyph.latexError]))
      if (prior) { prior.end = line.end; for (const glyph of glyphs) prior.glyphs.push(glyph) }
      else result.set(id, { start: line.start, end: line.end, glyphs })
    }
    return [...result.entries()].sort(([a], [b]) => a.localeCompare(b)).map(([id, value]) => JSON.stringify([id, value.start, value.end, value.glyphs]))
  }
  const keys = (values: readonly string[]) => [...new Set(values)].sort()
  const objects = (layout: Fragment) => ({
    images: layout.images.filter(image => !image.repeatedHeader).map(image => JSON.stringify([image.blockId, image.src, image.alt,
      image.anchor && [targetKey(image.anchor.target), image.anchor.startOffset, image.anchor.endOffset], image.objectImage, image.angle, image.flipX, image.flipY, image.crop, image.wrappingStyle, image.layer])).sort(),
    cells: keys(layout.cells.map(cell => JSON.stringify([cell.tableId, cell.cellId, targetKey(cell.target), cell.row, cell.columnIndex, cell.rowSpan, cell.colSpan, cell.depth]))),
    tables: keys((layout.tableFragments ?? []).flatMap(table => [JSON.stringify([table.tableId, table.depth]), ...table.rows.map(row => JSON.stringify([table.tableId, row.id]))])),
    dividers: keys(layout.dividers.map(divider => JSON.stringify([divider.blockId, divider.color, divider.style,
      divider.vertical ? divider.width : divider.height, divider.vertical, divider.paragraphBorderSide, divider.noteSeparator]))),
    containers: keys((layout.containers ?? []).map(container => JSON.stringify([container.blockId, container.kind, container.callout,
      container.quoteLineColor, container.codeWrap, container.columnGroup?.columnIds]))),
  })
  return JSON.stringify(text(before)) === JSON.stringify(text(after)) && JSON.stringify(objects(before)) === JSON.stringify(objects(after))
}
