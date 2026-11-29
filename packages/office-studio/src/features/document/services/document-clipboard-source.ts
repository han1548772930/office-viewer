import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { runText } from '../model/document-model'
import { visitDocumentBlocks } from '../model/document-structural-blocks'
import type { DocumentClipboardTextSlice } from './document-clipboard-ranges'

const record = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)
// Parsed source nodes are provenance, not a second clipboard body. Native
// property fragments (propertiesXml) and unknown attributes remain intact.
const contentKeys = new Set(['children', 'nodes', 'blocks', 'paragraphs', 'runs', 'inlines', 'content', 'text', 'dataStream',
  'xml', 'sourceXml', 'sourceHtml', 'html', 'baselineText', 'documentTextFields', 'nativeFieldSource', 'bookmarks', 'comments'])
function properties(value: unknown, depth = 0): unknown {
  if (depth > 64) throw new RangeError('剪贴板来源属性嵌套超过预算。')
  if (Array.isArray(value)) return value.map(entry => properties(entry, depth + 1))
  if (!record(value)) return value
  const result: Record<string, unknown> = {}
  for (const [key, entry] of Object.entries(value)) if (!contentKeys.has(key)) result[key] = properties(entry, depth + 1)
  return result
}

/** All copied source snapshots describe the current selected text. In
 * particular a cropped table cannot carry its old full-table HTML or XML. */
export function sanitizeDocumentClipboardSources(blocks: DocumentBlock[]): void {
  visitDocumentBlocks(blocks, block => {
    delete block.metadata.html
    delete block.metadata.sourceHtml
    delete block.metadata.nativeFieldSource
    if (record(block.metadata.source)) block.metadata.source = properties(block.metadata.source)
    const paragraph = block.metadata.univerBodyParagraphSource
    if (record(paragraph)) {
      if (record(paragraph.paragraph)) paragraph.paragraph = properties(paragraph.paragraph)
      paragraph.baselineText = runText(block.runs)
      delete paragraph.spans
    }
    const code = block.metadata.codeBlock
    if (record(code)) code.source = runText(block.runs)
    for (const run of block.runs) {
      if (!run.metadata) continue
      delete run.metadata.html
      delete run.metadata.sourceHtml
      if (record(run.metadata.source)) run.metadata.source = { ...properties(run.metadata.source) as Record<string, unknown>, text: run.text }
      const source = run.metadata.univerBodyRunSource
      if (record(source) && record(source.textRun)) source.textRun = properties(source.textRun)
    }
  })
}

/** Retained, unmodeled stream tokens travel with only their selected native
 * definition. Modeled fields/bookmarks are regenerated from real ranges. */
export function projectDocumentClipboardTokenSources(model: DocumentModel, slices: readonly DocumentClipboardTextSlice[]): void {
  const source = record(model.metadata?.univerBodySource) ? model.metadata.univerBodySource : undefined
  const body = record(source?.body) ? source.body : undefined, resources = record(source?.resources) ? source.resources : undefined
  const modeled = new Set(Array.isArray(source?.modeledRangeIds) ? source.modeledRangeIds.filter((id): id is string => typeof id === 'string') : [])
  for (const slice of slices) {
    const original = slice.source.metadata.univerBodyParagraphSource, copied = slice.copy.metadata.univerBodyParagraphSource
    if (!record(original) || !record(copied)) continue
    const tokens = Array.isArray(original.boundaryTokens) ? original.boundaryTokens : [], kept: Record<string, unknown>[] = [], sources: Record<string, unknown>[] = []
    for (const value of tokens) {
      if (!record(value) || !Number.isSafeInteger(value.offset) || typeof value.text !== 'string' || !Number.isSafeInteger(value.sourceIndex)) throw new TypeError('剪贴板结构标记来源无效。')
      const offset = Number(value.offset), point = slice.start === slice.end
      if (offset < slice.start || offset > slice.end || !point && offset === slice.end
        || typeof value.sourceRangeId === 'string' && modeled.has(value.sourceRangeId) && slice.copy.metadata.noteSeparator === undefined) continue
      const token = { ...cloneModel(value), offset: offset - slice.start }
      const inherited = Array.isArray(original.retainedTokenSources) ? original.retainedTokenSources.find(candidate => record(candidate) && candidate.sourceIndex === value.sourceIndex) : undefined
      const raw = Array.isArray(body?.customRanges) ? body.customRanges.find(candidate => record(candidate) && candidate.rangeId === value.sourceRangeId && candidate.startIndex === value.sourceIndex) : undefined
      const custom = [...(Array.isArray(body?.customBlocks) ? body.customBlocks : []), ...(Array.isArray(body?.docxRawCustomBlocks) ? body.docxRawCustomBlocks : [])]
        .find(candidate => record(candidate) && candidate.startIndex === value.sourceIndex)
      const drawingId = record(custom) ? custom.blockId : undefined, drawings = record(resources?.drawings) ? resources.drawings : undefined
      const definition = record(inherited) ? cloneModel(inherited) : { sourceIndex: value.sourceIndex,
        ...(record(raw) ? { customRange: cloneModel(raw) } : {}), ...(record(custom) ? { customBlock: cloneModel(custom), rawCustomBlock: Array.isArray(body?.docxRawCustomBlocks) && body.docxRawCustomBlocks.includes(custom) } : {}),
        ...(typeof drawingId === 'string' && drawings?.[drawingId] !== undefined ? { drawing: cloneModel(drawings[drawingId]) } : {}) }
      kept.push(token); sources.push(definition)
    }
    if (kept.length) { copied.boundaryTokens = kept; copied.retainedTokenSources = sources }
    else { delete copied.boundaryTokens; delete copied.retainedTokenSources }
    copied.baselineText = runText(slice.copy.runs)
    delete copied.spans
  }
}
