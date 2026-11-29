import type { DocumentBlock } from '../../../domain/model'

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
