import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { documentTableGrid, documentTableWholeRange } from './document-table-grid'
import { createDocumentTableViewSelection } from './document-table-selection'
import { documentBlockAncestry, tableForBlock, runText, runsForTarget, textTargets, type DocumentSelection } from './document-model'
import { documentBlockChildContainers, isDocumentStructuredBlock, isDocumentTextBlock, visitDocumentBlocks } from './document-structural-blocks'

export interface DocumentMoveBlockCommand {
  id: 'doc.command.move-block'
  blockId: string
  targetBlockId: string
  position: 'before' | 'after'
}

export interface DocumentBlockMoveEntry {
  block: DocumentBlock
  container: DocumentBlock[]
  index: number
  columnGroupId?: string
  hasColumns: boolean
}

/** Tables define separate drag scopes. Within that scope a quote, callout, code block
 * or nested table moves as a unit. A column offers its own children as anchors. */
export function documentBlockMoveEntries(model: DocumentModel, sourceId: string): Map<string, DocumentBlockMoveEntry> {
  const path = documentBlockAncestry(model, sourceId)
  const entries = new Map<string, DocumentBlockMoveEntry>()
  if (!path) return entries
  let root = model.blocks
  for (let i = path.length - 2; i >= 0; i--) {
    const table = path[i]!
    if (table.type !== DocBlockType.Table) continue
    const cell = documentBlockChildContainers(table).find(children => children.includes(path[i + 1]!))
    if (!cell) return entries
    root = cell
    break
  }
  function collect(container: DocumentBlock[], columnGroupId?: string) {
    for (const [index, block] of container.entries()) {
      if (block.type === DocBlockType.Columns) {
        if (!columnGroupId) for (const column of block.columns?.columns ?? []) collect(column.blocks, block.id)
        continue
      }
      if (!isDocumentTextBlock(block) && !isDocumentStructuredBlock(block) && block.type !== DocBlockType.Table) continue
      let hasColumns = false
      if (block.type === DocBlockType.Table || isDocumentStructuredBlock(block)) visitDocumentBlocks([block], child => {
        if (child.type === DocBlockType.Columns) hasColumns = true
      })
      entries.set(block.id, { block, container, index, columnGroupId, hasColumns })
    }
  }
  collect(root)
  return entries
}

export function documentBlockMoveAllowed(source: DocumentBlockMoveEntry, target: DocumentBlockMoveEntry, position: 'before' | 'after'): boolean {
  if (source.block === target.block || (target.columnGroupId && source.hasColumns)) return false
  const at = target.index + (position === 'after' ? 1 : 0)
  return source.container !== target.container || at < source.index || at > source.index + 1
}

export function documentMovedBlockSelection(model: DocumentModel, source: DocumentBlock): DocumentSelection {
  if (source.type === DocBlockType.Table) {
    const table = tableForBlock(source)
    if (!table) throw new RangeError('表格数据已不存在。')
    return createDocumentTableViewSelection(model, source.id, documentTableWholeRange(documentTableGrid(table)), 'table')
  }
  const ids = new Set<string>()
  visitDocumentBlocks([source], block => { ids.add(block.id) })
  const targets = textTargets(model).filter(target => ids.has(target.cellBlockId ?? target.blockId))
  const first = targets[0], last = targets.at(-1)
  if (!first || !last) throw new RangeError('移动块没有可定位的文字。')
  return { anchor: { ...first, offset: 0 }, focus: { ...last, offset: runText(runsForTarget(model, last)).length } }
}
