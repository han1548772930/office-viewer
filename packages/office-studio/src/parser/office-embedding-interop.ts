import type { DocumentModel, SpreadsheetSheet } from '../domain/model'
import { OFFICE_EMBEDDED_DOC_BLOCK, OFFICE_EMBEDDED_SHEET_TAB, readOfficeEmbeddedAnchor } from '../domain/office-embedded-anchor'
import { visitDocumentBlocks } from '../features/document/model/document-structural-blocks'
import { documentStoredBlockHosts } from '../features/document/model/document-block-host'

function object(value: unknown): Record<string, unknown> | undefined {
  return value !== null && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : undefined
}

export function restoreNativeDocumentEmbedAnchors(model: DocumentModel, rawRegistry: unknown): void {
  const registry = object(rawRegistry)
  if (!registry) return
  const restore = (blocks: DocumentModel['blocks']): void => visitDocumentBlocks(blocks, block => {
    const details = object(object(block.metadata.source)?.details)
    const bookmarks = details?.bookmarks
    if (!Array.isArray(bookmarks)) return
    for (const bookmark of bookmarks) {
      const name = object(bookmark)?.name
      if (typeof name !== 'string' || !/^office_embed_v1_\d+$/.test(name) || !Object.hasOwn(registry, name)) continue
      const anchor = readOfficeEmbeddedAnchor(registry[name])
      if (anchor) {
        block.metadata[OFFICE_EMBEDDED_DOC_BLOCK] = anchor
        break
      }
    }
  })
  restore(model.blocks)
  for (const { blocks } of documentStoredBlockHosts(model)) restore(blocks)
}

const nativeSheetTabName = /^_OfficeStudio_EmbeddedTab_V1_(\d{2})_(\d{2})$/i

/** Reads only complete per-sheet sets. Imported private transport names are
 * consumed by the projection so they are neither user formulas nor stale refs. */
export function restoreNativeSheetEmbedTabs(sheets: readonly SpreadsheetSheet[], localNames: readonly unknown[], rawRegistry?: unknown): unknown[] {
  const ordinaryNames: unknown[] = []
  const candidates = new Map<string, { count: number; chunks: Map<number, string>; invalid: boolean }>()
  for (const value of localNames) {
    const entry = object(value), name = entry?.name
    const part = typeof name === 'string' ? nativeSheetTabName.exec(name) : null
    if (!part || typeof entry?.sheet !== 'string') { ordinaryNames.push(value); continue }
    const position = Number(part[1]), count = Number(part[2])
    const literal = typeof entry.refersTo === 'string' ? /^=?"([A-Za-z0-9+/=]{1,160})"$/.exec(entry.refersTo.trim()) : null
    const bucket = candidates.get(entry.sheet) ?? { count, chunks: new Map<number, string>(), invalid: false }
    candidates.set(entry.sheet, bucket)
    if (!literal || position < 1 || position > count || count > 20 || count !== bucket.count || bucket.chunks.has(position)) {
      bucket.invalid = true
      continue
    }
    bucket.chunks.set(position, literal[1]!)
  }
  for (const sheet of sheets) {
    const bucket = candidates.get(sheet.name)
    if (!bucket || bucket.invalid || bucket.chunks.size !== bucket.count) continue
    const payload = Array.from({ length: bucket.count }, (_, index) => bucket.chunks.get(index + 1)).join('')
    try {
      const data = Uint8Array.from(atob(payload), character => character.charCodeAt(0))
      let anchor = readOfficeEmbeddedAnchor(JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(data)))
      const stored = readOfficeEmbeddedAnchor(object(rawRegistry)?.[sheet.name])
      if (stored && anchor && stored.embeddingId === anchor.embeddingId && stored.childId === anchor.childId
        && stored.parentUnitId === anchor.parentUnitId && stored.displayTarget?.subUnitId === anchor.displayTarget?.subUnitId) anchor = stored
      if (anchor) (sheet.metadata ??= {})[OFFICE_EMBEDDED_SHEET_TAB] = anchor
    } catch (error) {
      if (!(error instanceof SyntaxError || error instanceof TypeError || error instanceof DOMException)) throw error
    }
  }
  return ordinaryNames
}
