import { DocBlockType } from '../domain/document-kinds'
import type { DocumentModel } from '../domain/model.ts'
import { DOCUMENT_STORY_KEYS } from '../features/document/model/document-story.ts'

/** Canonical JSON uses ECMAScript number spelling and UTF-16 object-key order.
 * The native writer implements the same representation before checking a story.
 */
export function nativeStoryBlocksFingerprint(blocks: unknown): string {
  const canonical = (value: unknown): string => Array.isArray(value) ? '['+value.map(item=>item===undefined?'null':canonical(item)).join(',')+']'
    : value && typeof value==='object' ? '{'+Object.keys(value).filter(key=>Reflect.get(value,key)!==undefined).sort()
      .map(key=>JSON.stringify(key)+':'+canonical(Reflect.get(value,key))).join(',')+'}' : JSON.stringify(value) ?? 'null'
  const bytes = new TextEncoder().encode(canonical(blocks))
  let hash = 0xcbf29ce484222325n
  for (const byte of bytes) hash = BigInt.asUintN(64,(hash^BigInt(byte))*0x100000001b3n)
  return hash.toString(16).padStart(16,'0')
}

/** Retained native objects can keep an unchanged story without overriding edits. */
export function captureNativeWatermarkStoryBaselines(model: DocumentModel): void {
  const source = model.metadata?.nativeDocumentWatermarkSource
  if (!source || typeof source!=='object' || !('nativeSource' in source)) return
  const native = source.nativeSource
  if (!native || typeof native!=='object' || !('retained' in native) || !Array.isArray(native.retained)) return
  const parts = new Set(native.retained.flatMap(value=>value && typeof value==='object' && typeof value.partName==='string'?[value.partName.toLowerCase()]:[]))
  if (!parts.size) return
  for (const section of Object.values(model.sectionHeaderFooters ?? {})) for (const story of DOCUMENT_STORY_KEYS) {
    const content = section.storyContent?.[story], owner = content?.metadata?.officeStoryBlockSource
    if (!content?.blocks || !owner || typeof owner!=='object' || !('partName' in owner) || typeof owner.partName!=='string'
      || !parts.has(owner.partName.toLowerCase())) continue
    const blockOwners: { partName: string; nodeId: string; blockId: string }[] = []
    const ownerPart = owner.partName
    const cellOwners: { tableNodeId: string; partName: string; tableId: string; rowId: string; cellId: string; sourceRowIndex: number; columnIndex: number }[] = []
    const record = (value: unknown): Record<string, unknown> | undefined => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : undefined
    const visit = (blocks: unknown[], depth: number): void => {
      if (depth > 64) throw new RangeError('原生水印内容区来源超过 64 层。')
      for (const value of blocks) {
        const block = record(value), metadata = record(block?.metadata)
        if (!block || typeof block.id !== 'string') continue
        const refs = metadata?.sourceRefs ?? record(metadata?.source)?.sourceRefs
        const own = Array.isArray(refs) ? refs.flatMap(value => {
          const ref = record(value)
          return ref && typeof ref.partName === 'string' && typeof ref.nodeId === 'string'
            ? [{ partName: ref.partName, nodeId: ref.nodeId, blockId: block.id as string }] : []
        }) : []
        blockOwners.push(...own)
        if (block.type !== DocBlockType.Table) continue
        const rows = record(metadata?.table)?.rows
        if (!Array.isArray(rows)) continue
        const tableRef = own.find(ref => ref.partName.toLowerCase() === ownerPart.toLowerCase())
        rows.forEach((value, rowIndex) => {
          const row = record(value)
          if (!row || !Array.isArray(row.cells)) return
          for (const value of row.cells) {
            const cell = record(value)
            if (!cell || typeof cell.id !== 'string') continue
            if (tableRef && Number.isSafeInteger(cell.columnIndex) && Number(cell.columnIndex) >= 0) {
              const span = Number.isSafeInteger(cell.rowSpan) && Number(cell.rowSpan) >= 1 ? Number(cell.rowSpan) : 1
              for (let sourceRowIndex = rowIndex; sourceRowIndex < Math.min(rows.length, rowIndex + span); sourceRowIndex++) {
                const sourceRow = record(rows[sourceRowIndex])
                cellOwners.push({ tableNodeId: tableRef.nodeId, partName: tableRef.partName, tableId: block.id as string,
                  rowId: typeof sourceRow?.id === 'string' ? sourceRow.id : `${block.id}-row-${sourceRowIndex}`,
                  cellId: cell.id, sourceRowIndex, columnIndex: Number(cell.columnIndex) })
              }
            }
            if (Array.isArray(cell.blocks)) visit(cell.blocks, depth + 1)
            const continuation = record(record(cell.style)?.nativeContinuationContent)
            if (continuation) for (const value of Object.values(continuation)) {
              const row = record(value)
              if (Array.isArray(row?.blocks)) visit(row.blocks, depth + 1)
            }
          }
        })
      }
    }
    visit(content.blocks, 0)
    content.metadata = { ...content.metadata, officeStoryBlockSource: { ...owner,
      nativeWatermarkBlockOwners: blockOwners, nativeWatermarkCellOwners: cellOwners,
      nativeWatermarkBaseline: nativeStoryBlocksFingerprint(content.blocks) } }
  }
}
