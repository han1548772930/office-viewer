import type { DocumentBlock } from '../../../domain/model'
import { documentId } from '../model/document-model'
import { visitDocumentBlocks } from '../model/document-structural-blocks'

export interface DocumentClipboardTokenSource {
  sourceIndex: number
  customRange?: Record<string, unknown>
  customBlock?: Record<string, unknown>
  rawCustomBlock?: boolean
  drawing?: Record<string, unknown>
}
const record = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)

/** Lookup is confined to this real paragraph's retained token, never a prior
 * full body. The caller regenerates output offsets and IDs. */
export function documentClipboardBoundaryTokenSource(block: DocumentBlock, sourceIndex: number): DocumentClipboardTokenSource | undefined {
  const source = block.metadata.univerBodyParagraphSource
  if (!record(source) || source.retainedTokenSources === undefined) return undefined
  if (!Array.isArray(source.retainedTokenSources) || source.retainedTokenSources.length > 250_000) throw new TypeError('剪贴板结构标记集合无效。')
  const candidates = source.retainedTokenSources.filter(value => record(value) && value.sourceIndex === sourceIndex)
  if (candidates.length > 1) throw new TypeError('剪贴板结构标记来源重复。')
  if (!candidates.length) return undefined
  const value = candidates[0]!
  if (!record(value) || !Number.isSafeInteger(value.sourceIndex)
    || value.customRange !== undefined && !record(value.customRange) || value.customBlock !== undefined && !record(value.customBlock)
    || value.drawing !== undefined && !record(value.drawing) || value.rawCustomBlock !== undefined && typeof value.rawCustomBlock !== 'boolean') throw new TypeError('剪贴板结构标记来源无效。')
  return value as unknown as DocumentClipboardTokenSource
}

/** Retained definitions need fresh identities for each paste, just like
 * modeled ranges and images. Source indices remain local to their paragraph. */
export function rebindDocumentClipboardBoundarySources(blocks: DocumentBlock[]): void {
  const rangeIds = new Map<string, string>(), drawingIds = new Map<string, string>()
  visitDocumentBlocks(blocks, block => {
    const paragraph = block.metadata.univerBodyParagraphSource
    if (!record(paragraph) || !Array.isArray(paragraph.retainedTokenSources)) return
    for (const candidate of paragraph.retainedTokenSources) {
      if (!record(candidate)) throw new TypeError('粘贴保留标记的来源无效。')
      const range = candidate.customRange
      if (record(range) && typeof range.rangeId === 'string') {
        const previous = range.rangeId, next = rangeIds.get(previous) ?? documentId('retained-range')
        rangeIds.set(previous, next); range.rangeId = next
        for (const token of Array.isArray(paragraph.boundaryTokens) ? paragraph.boundaryTokens : []) {
          if (record(token) && token.sourceRangeId === previous) token.sourceRangeId = next
        }
      }
      const custom = candidate.customBlock
      if (record(custom) && typeof custom.blockId === 'string') {
        const previous = custom.blockId, next = drawingIds.get(previous) ?? documentId('retained-drawing')
        drawingIds.set(previous, next); custom.blockId = next
        const drawing = candidate.drawing
        if (record(drawing)) for (const key of ['id', 'drawingId', 'blockId']) if (drawing[key] === previous) drawing[key] = next
      }
    }
  })
}
