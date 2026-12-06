import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { sliceRuns, type DocumentRun } from './document-model'
import { DOCUMENT_REVIEW_ONLY_ERROR } from './document-review-protection'
import { projectDocumentStoryBlocks } from './document-story-blocks'
import { applyDocumentParagraphFormat, documentParagraphFormat } from './document-paragraph-format-revisions'

interface TextSpan { beforeStart: number; beforeEnd: number; afterStart: number; afterEnd: number }

/** Compare styles and inline objects independently of run splitting and generated ids. */
function runSurface(runs: readonly DocumentRun[], from: number, to = Infinity): Array<{ text: string; properties: object }> {
  const surface: Array<{ text: string; properties: object }> = []
  for (const { text, id: _id, ...properties } of sliceRuns(runs, from, to, true)) {
    const last = surface.at(-1)
    if (last && text && last.text && equivalentModelData(last.properties, properties)) last.text += text
    else surface.push({ text, properties })
  }
  return surface
}

/** A text edit may split adjacent runs but must preserve all unchanged characters and their formatting. */
export function assertProtectedDocumentRunSurface(before: readonly DocumentRun[], after: readonly DocumentRun[], edits: readonly TextSpan[]): void {
  let oldOffset = 0, newOffset = 0
  for (const edit of edits) {
    if (!equivalentModelData(runSurface(before, oldOffset, edit.beforeStart), runSurface(after, newOffset, edit.afterStart))) {
      throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
    }
    oldOffset = edit.beforeEnd
    newOffset = edit.afterEnd
  }
  if (!equivalentModelData(runSurface(before, oldOffset), runSurface(after, newOffset))) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
}

function withoutRenderHtml(value: DocumentBlock['metadata'], markers = false): object {
  const { html: _html, ...metadata } = value ?? {}
  if (markers) delete metadata.officeNoteBodyMarkers
  return metadata
}

/** All other authored content must be unchanged, including placements and
 * paragraph properties. Only the run arrays already checked by the revision
 * engine and removed HTML caches can differ in the body. */
export function assertProtectedDocumentContent(before: DocumentModel, after: DocumentModel,
  runPairs: ReadonlyMap<DocumentBlock, DocumentBlock>, htmlInvalidated: ReadonlySet<DocumentBlock>,
  markerPairs: ReadonlyMap<DocumentBlock, DocumentBlock> = new Map(),
  formatPairs: ReadonlyMap<DocumentBlock, DocumentBlock> = new Map()): void {
  const root = ({ metadata, ...model }: DocumentModel) => {
    const { documentRevisions: _revisions, documentReviewProtection: _protection, ...rest } = metadata ?? {}
    return { ...model, metadata: rest }
  }
  if (!equivalentModelData(root(before), root(after), ['blocks', 'footnotes', 'endnotes', 'comments', 'permissionRules', 'name', 'modified', 'wordCount'])) {
    throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
  }
  const matchingBody = (left: unknown, right: unknown): boolean => {
    if (Object.is(left, right)) return true
    if (Array.isArray(left)) return Array.isArray(right) && left.length === right.length && left.every((value, i) => matchingBody(value, right[i]))
    if (!left || !right || typeof left !== 'object' || typeof right !== 'object' || Array.isArray(right)) return false
    const previous = left as Record<string, unknown>
    let next = right as Record<string, unknown>
    const paragraph = runPairs.get(left as DocumentBlock) === right
    const markers = markerPairs.get(left as DocumentBlock) === right
    if (formatPairs.get(left as DocumentBlock) === right) {
      const restored = { ...(right as DocumentBlock), metadata: { ...(right as DocumentBlock).metadata } }
      applyDocumentParagraphFormat(restored, documentParagraphFormat(left as DocumentBlock))
      // Cache removal is permitted; an inserted/modified cache remains observable.
      if ((right as DocumentBlock).metadata.html !== undefined) restored.metadata.html = (right as DocumentBlock).metadata.html
      next = restored as unknown as Record<string, unknown>
    }
    const keys = new Set([...Object.keys(previous), ...Object.keys(next)])
    for (const name of keys) {
      if (paragraph && name === 'runs') continue
      if (name === 'metadata' && markers) {
        const a = previous.metadata as DocumentBlock['metadata'], b = next.metadata as DocumentBlock['metadata']
        const source = a?.officeNoteBodyMarkers as { version?: unknown; kind?: unknown } | undefined
        const current = b?.officeNoteBodyMarkers as { version?: unknown; kind?: unknown; markers?: unknown } | undefined
        // Only an already explicit note can acquire a positioned symbol in a
        // different paragraph. Empty metadata may never hide an implicit label.
        if (current?.version !== 1 || (source
          ? source.version !== 1 || source.kind !== current.kind
          : !Array.isArray(current.markers) || !current.markers.length)) return false
        const html = htmlInvalidated.has(right as DocumentBlock) && b.html === undefined
        if (html ? equivalentModelData(withoutRenderHtml(a, true), withoutRenderHtml(b, true))
          : equivalentModelData({ ...a, officeNoteBodyMarkers: undefined }, { ...b, officeNoteBodyMarkers: undefined })) continue
      }
      if (name === 'metadata' && htmlInvalidated.has(right as DocumentBlock) && (next.metadata as DocumentBlock['metadata'] | undefined)?.html === undefined) {
        if (equivalentModelData(withoutRenderHtml(previous.metadata as DocumentBlock['metadata']), next.metadata)) continue
      }
      if (!matchingBody(previous[name], next[name])) return false
    }
    return true
  }
  if (!matchingBody(before.blocks, after.blocks)) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
  for (const kind of ['footnotes', 'endnotes'] as const) {
    const old = before[kind] ?? {}, current = after[kind] ?? {}
    if (!equivalentModelData(Object.keys(old).sort(), Object.keys(current).sort())) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
    for (const id of Object.keys(old)) {
      const previous = old[id]!, next = current[id]!
      if (equivalentModelData(previous, next)) continue
      if (!previous.content?.blocks || !next.content?.blocks) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
      const projected = projectDocumentStoryBlocks(next.content, 'display')
      if (next.text !== projected.text || !equivalentModelData(next.content.runs, projected.content.runs)
        || !equivalentModelData(next.content.paragraphs, projected.content.paragraphs)) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
      if (!equivalentModelData(previous, next, ['text', 'content'])
        || !equivalentModelData(previous.content, next.content, ['runs', 'paragraphs', 'blocks'])
        || !matchingBody(previous.content.blocks, next.content.blocks)) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
    }
  }
}
