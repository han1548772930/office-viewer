import { DocBlockType } from '../../../domain/document-kinds'
import { copyDocumentTableSlotWidth } from '../model/document-table-merge-origin'
import { documentTableSlotAppearance } from '../model/document-table-merge-origin'
import { documentTableSplitContents } from '../model/document-table-merge-origin'
import type { DocumentBlock } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentId, tableForBlock } from '../model/document-model'
import { blockNumberingDefinition, blockNumberingId, consecutiveNumberingGroup } from '../model/document-numbering'
import { documentTableGrid } from '../model/document-table-grid'
import { documentTableCellContentContainers, rebindDocumentTableContinuations } from '../model/document-table-continuations'
import { documentTextFieldRanges, documentTextFields, remapDocumentTextFieldIds } from '../model/document-text-fields'
import { documentStructuredChildContainers, validateDocumentStructuredBlock } from '../model/document-structural-blocks'
import { documentImageAtom, setDocumentImageAtom } from '../images/document-image-atom'
import { normalizeDocumentImage } from '../images/document-image-model'
import { documentShapeAtom, setDocumentShapeAtom } from '../shapes/document-shape-anchors'
import { copyDocumentShapeAuthors, documentShapeClipboardSource, type DocumentShapeCopyContext } from '../shapes/document-shape-copy'
import {documentChartAtom,setDocumentChartAtom} from '../charts/document-chart-model'
import {rebindDocumentImageNativeSource} from '../shapes/document-shape-native-source'
import { prepareDocumentClipboardBookmarks } from './document-bookmark-paste'
import { rebindDocumentClipboardBoundarySources } from './document-clipboard-token-source'
import { copyDocumentEmbeddedBlocks } from './document-embedded-copy'

/** Clipboard blocks are borrowed input; IDs and continuation bindings belong to each new paste. */
export function copyDocumentBlocksForPaste(blocks: readonly DocumentBlock[], shapeContext?: DocumentShapeCopyContext,
  isolateNumbering = false): DocumentBlock[] {
  const payloads=blocks.map(block=>block.metadata?.documentClipboardDrawings).filter(value=>value!==undefined)
  if(payloads.length>1)throw new TypeError('复制形状来源重复。')
  if(shapeContext&&payloads.length)shapeContext={...shapeContext,source:{...documentShapeClipboardSource(payloads[0],shapeContext.source),blocks:cloneModel([...blocks])}}
  let blockCount = 0, cellCount = 0
  const sourceIds = new Set<string>(), imageIds = new Set<string>()
  const shapeIds=new Map<string,string>(),copiedImageIds=new Map<string,string>()
  const chartIds=new Map<string,string>()
  const inspect = (items: readonly DocumentBlock[], depth: number) => {
    if (depth > 64) throw new RangeError('粘贴内容超过文档嵌套预算')
    for (const block of items) {
      if (!block || typeof block.id !== 'string' || !block.id || sourceIds.has(block.id) || !Array.isArray(block.runs)
        || !block.style || !block.metadata) throw new TypeError('复制范围必须包含标识唯一的文档块')
      sourceIds.add(block.id)
      if (block.type === DocBlockType.Image) {
        if (imageIds.has(block.id)) throw new TypeError('复制范围含重复的图片标识。')
        imageIds.add(block.id)
      }
      for (const run of block.runs) {
        const chart=documentChartAtom(run);if(chart){if(chartIds.has(chart.chartId))throw new TypeError('复制范围含重复图表引用。');chartIds.set(chart.chartId,shapeContext?documentId('chart'):chart.chartId)}
        const shape=documentShapeAtom(run)
        if(shape){if(shapeIds.has(shape.shapeId))throw new TypeError('复制范围含重复的形状引用。');shapeIds.set(shape.shapeId,shapeContext?documentId('shape'):shape.shapeId)}
        const atom = documentImageAtom(run)
        if (run.metadata?.imageAtom !== undefined && !atom) throw new TypeError('复制范围含无效的图片原子。')
        if (atom) {
          if (imageIds.has(atom.imageId)) throw new TypeError('复制范围含重复的图片标识。')
          imageIds.add(atom.imageId); normalizeDocumentImage(atom.image)
        }
      }
      validateDocumentStructuredBlock(block)
      if (++blockCount > 250_000) throw new RangeError('粘贴内容超过单次文档块预算')
      for (const content of documentStructuredChildContainers(block)) inspect(content, depth + 1)
      const table = tableForBlock(block)
      if (!table) continue
      const grid = documentTableGrid(table)
      cellCount += grid.rowCount * grid.columnCount
      if (cellCount > 250_000) throw new RangeError('粘贴内容超过单次单元格预算')
      for (const owner of grid.anchors) for (const content of documentTableCellContentContainers(owner.cell)) inspect(content, depth + 1)
    }
  }
  inspect(blocks, 0)
  documentTextFieldRanges({ blocks: [...blocks] })
  const copies = cloneModel([...blocks]), blockIds = new Map<string, string>(), paragraphs: DocumentBlock[] = []
  const runIds = new Map<string, string>()
  const listIds = new Map<string, string>()
  const numberingIds = new Map<string, string>()
  const copiedNumberingId = (previous: string) => {
    let id = numberingIds.get(previous)
    if (!id) {
      id = documentId('list')
      numberingIds.set(previous, id)
    }
    return id
  }
  const visit = (container: DocumentBlock[]) => {
    for (const block of container) {
      const nextId = documentId(block.type)
      if(block.type===DocBlockType.Image)copiedImageIds.set(block.id,nextId)
      blockIds.set(block.id, nextId)
      block.id = nextId
      block.runs = block.runs.map(run => {
        const atom = documentImageAtom(run),shape=documentShapeAtom(run),chart=documentChartAtom(run), copied = { ...run, id: documentId('run') }
        runIds.set(run.id, copied.id)
        if (atom){const id=documentId('image');copiedImageIds.set(atom.imageId,id);setDocumentImageAtom(copied,id,cloneModel(atom.image))}
        if(shape)setDocumentShapeAtom(copied,shapeIds.get(shape.shapeId)!)
        if(chart)setDocumentChartAtom(copied,chartIds.get(chart.chartId)!)
        return copied
      })
      delete block.metadata.html
      delete block.metadata.documentClipboardDrawings
      delete block.metadata.documentClipboardBookmarks
      delete block.metadata.documentPasteBookmarks
      if (block.checklist) {
        const previous = block.checklist.listId
        if (!listIds.has(previous)) listIds.set(previous, documentId('checklist'))
        block.checklist.listId = listIds.get(previous)!
      } else if (isolateNumbering) {
        const previous = blockNumberingId(block)
        if (previous) {
          const definition = blockNumberingDefinition(block)
          const group = definition && consecutiveNumberingGroup(definition, previous)
          const id = copiedNumberingId(group?.primary ? group.id : previous)
          if (block.list) block.list.id = id
          block.metadata.numberingListId = id
          if (definition && group && definition.instance.consecutiveListId != null) {
            definition.instance.consecutiveListId = copiedNumberingId(group.id)
            block.metadata.numberingDefinition = definition
          }
        }
      }
      paragraphs.push(block)
      if (block.columns) for (const column of block.columns.columns) column.id = documentId('column')
      for (const content of documentStructuredChildContainers(block)) visit(content)
      const table = tableForBlock(block)
      if (!table) continue
      // Read before changing row/cell IDs so invalid source continuations cannot be silently discarded.
      const grid = documentTableGrid(table)
      let occupied: Set<string> | undefined
      for (const owner of grid.anchors) {
        if (!owner.cell.mergeOrigin) continue
        // Only carry a complete partition of the live source. Do not trust foreign slot IDs.
        occupied ??= new Set(grid.anchors.map(entry => entry.cell.id))
        if (!documentTableSplitContents(grid, owner, occupied)) delete owner.cell.mergeOrigin
      }
      const rowIds = new Map(table.rows.map(row => [row.id, documentId('row')]))
      for (const row of table.rows) row.id = rowIds.get(row.id)!
      for (const [rowIndex, row] of table.rows.entries()) for (const cell of row.cells) {
        const previousCellId = cell.id, contents = documentTableCellContentContainers(cell)
        cell.id = documentId('cell')
        for (const content of contents) visit(content)
        const origin = cell.mergeOrigin
        if (origin) {
          origin.rows = origin.rows.map(id => rowIds.get(id)!)
          origin.cells = origin.cells.map((part, index) => ({ id: index === 0 ? cell.id : documentId('cell'),
            ...(part.width ? { width: copyDocumentTableSlotWidth(part.width) } : {}),
            ...(part.appearance ? { appearance: documentTableSlotAppearance(part.appearance) } : {}),
            blockIds: part.blockIds.map(id => blockIds.get(id)!), ...(part.inserted ? { inserted: true as const } : {}) }))
        }
        rebindDocumentTableContinuations(table, cell, rowIndex, previousCellId, rowIds)
      }
    }
  }
  visit(copies)
  const rebindImages=(items:DocumentBlock[])=>{for(const block of items){rebindDocumentImageNativeSource(block.metadata,copiedImageIds);for(const run of block.runs)if(run.metadata)rebindDocumentImageNativeSource(run.metadata,copiedImageIds);for(const content of documentStructuredChildContainers(block))rebindImages(content);const table=tableForBlock(block);if(table)for(const row of table.rows)for(const cell of row.cells)for(const content of documentTableCellContentContainers(cell))rebindImages(content)}}
  rebindImages(copies)
  const fieldIds = new Map<string, string>()
  for (const block of paragraphs) for (const field of documentTextFields(block)) fieldIds.set(field.id, documentId('field'))
  for (const block of paragraphs) remapDocumentTextFieldIds(block, blockIds, fieldIds)
  documentTextFieldRanges({ blocks: copies })
  prepareDocumentClipboardBookmarks(blocks, copies, blockIds, shapeContext?.destination)
  rebindDocumentClipboardBoundarySources(copies)
  if(shapeContext)copyDocumentShapeAuthors(shapeContext,copies,shapeIds,copiedImageIds,chartIds)
  if (shapeContext) copyDocumentEmbeddedBlocks(copies, blockIds, shapeContext.source, shapeContext.destination, shapeContext.permission, runIds)
  return copies
}
