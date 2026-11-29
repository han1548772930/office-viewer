import type { DocumentBlock } from '../../../domain/model'
import { documentTextFields, setDocumentTextFields, type DocumentTextField } from '../model/document-text-fields'
import type { DocumentRun } from '../model/document-model'
import { visitDocumentBlocks } from '../model/document-structural-blocks'

const record = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)

export interface DocumentBookmarkReferenceEditRange {
  blockId: string
  startOffset: number
  endOffset: number
  endBlockId?: string
}

/** Only bookmark-bound links and REF-family operands are rewritten. URL text,
 * labels, unrelated fields and unknown source metadata remain intact. */
export function remapDocumentBookmarkReferences(blocks: readonly DocumentBlock[], map: (idOrName: string) => string | undefined,
  owners?: { run?: (run: DocumentRun) => boolean; field?: (field: DocumentTextField) => boolean }): DocumentBookmarkReferenceEditRange[] {
  const edits: DocumentBookmarkReferenceEditRange[] = []
  const properties = (value: unknown) => {
    if (!record(value) || typeof value.headingId === 'string') return false
    let changed = false
    for (const key of ['bookmarkId', 'anchor'] as const) {
      if (typeof value[key] !== 'string') continue
      const mapped = map(value[key])
      if (mapped !== undefined && mapped !== value[key]) { value[key] = mapped; changed = true }
    }
    if (typeof value.target === 'string' && value.target.startsWith('#')) {
      const mapped = map(value.target.slice(1))
      if (mapped !== undefined && value.target !== `#${mapped}`) { value.target = `#${mapped}`; changed = true }
    }
    return changed
  }
  const instruction = (value: string | undefined): string | undefined => value?.replace(/^(\s*(?:REF|PAGEREF|NOTEREF)\s+)(?:"([^"]+)"|([^\s\\]+))/i,
    (match: string, prefix: string, quoted: string | undefined, bare: string | undefined) => {
      const mapped = map(quoted ?? bare ?? '')
      return mapped === undefined ? match : `${prefix}${quoted !== undefined || /\s/.test(mapped) ? `"${mapped}"` : mapped}`
    })
  visitDocumentBlocks([...blocks], block => {
    let offset = 0
    for (const run of block.runs) {
      if (owners?.run && !owners.run(run)) { offset += run.text.length; continue }
      let changed = false
      const link = run.metadata?.link, source = run.metadata?.univerBodyHyperlinkSource
      const heading = record(link) && typeof link.headingId === 'string' || record(source) && record(source.properties) && typeof source.properties.headingId === 'string'
      if (!heading && typeof run.href === 'string' && run.href.startsWith('#')) {
        const mapped = map(run.href.slice(1))
        if (mapped !== undefined && run.href !== `#${mapped}`) { run.href = `#${mapped}`; changed = true }
      }
      changed = properties(link) || changed
      if (record(source)) changed = properties(source.properties) || changed
      if (record(run.metadata?.officeHyperlinkSource)) changed = properties(run.metadata.officeHyperlinkSource) || changed
      if (changed) edits.push({ blockId: block.id, startOffset: offset, endOffset: offset + run.text.length })
      offset += run.text.length
    }
    const fields = documentTextFields(block)
    let changed = false
    const next = fields.map(field => {
      if (owners?.field && !owners.field(field)) return field
      const updated = instruction(field.instruction)
      if (updated === field.instruction) return field
      changed = true
      edits.push({ blockId: block.id, startOffset: field.startOffset, endOffset: field.endOffset,
        ...(field.endBlockId ? { endBlockId: field.endBlockId } : {}) })
      const metadata = { ...field.metadata }
      for (const key of ['source', 'univerBodyFieldSource'] as const) {
        const source = metadata[key]
        if (!record(source)) continue
        metadata[key] = { ...source, ...(typeof source.instruction === 'string' ? { instruction: instruction(source.instruction) } : {}),
          ...(record(source.properties) ? { properties: { ...source.properties,
            ...(typeof source.properties.instruction === 'string' ? { instruction: instruction(source.properties.instruction) } : {}) } } : {}) }
      }
      return { ...field, instruction: updated, metadata }
    })
    if (changed) setDocumentTextFields(block, next)
  })
  return edits
}
