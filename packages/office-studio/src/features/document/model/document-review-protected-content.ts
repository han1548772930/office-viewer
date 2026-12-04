import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { sliceRuns, type DocumentRun } from './document-model'
import { DOCUMENT_REVIEW_ONLY_ERROR } from './document-review-protection'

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

function withoutRenderHtml(value: DocumentBlock['metadata']): object {
  const { html: _html, ...metadata } = value ?? {}
  return metadata
}

/** All other authored content must be unchanged, including placements and
 * paragraph properties. Only the run arrays already checked by the revision
 * engine and removed HTML caches can differ in the body. */
export function assertProtectedDocumentContent(before: DocumentModel, after: DocumentModel,
  runPairs: ReadonlyMap<DocumentBlock, DocumentBlock>, htmlInvalidated: ReadonlySet<DocumentBlock>): void {
  const root = ({ metadata, ...model }: DocumentModel) => {
    const { documentRevisions: _revisions, documentReviewProtection: _protection, ...rest } = metadata ?? {}
    return { ...model, metadata: rest }
  }
  if (!equivalentModelData(root(before), root(after), ['blocks', 'comments', 'permissionRules', 'name', 'modified', 'wordCount'])) {
    throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
  }
  const matchingBody = (left: unknown, right: unknown): boolean => {
    if (Object.is(left, right)) return true
    if (Array.isArray(left)) return Array.isArray(right) && left.length === right.length && left.every((value, i) => matchingBody(value, right[i]))
    if (!left || !right || typeof left !== 'object' || typeof right !== 'object' || Array.isArray(right)) return false
    const previous = left as Record<string, unknown>, next = right as Record<string, unknown>
    const paragraph = runPairs.get(left as DocumentBlock) === right
    const keys = new Set([...Object.keys(previous), ...Object.keys(next)])
    for (const name of keys) {
      if (paragraph && name === 'runs') continue
      if (name === 'metadata' && htmlInvalidated.has(right as DocumentBlock) && (next.metadata as DocumentBlock['metadata'] | undefined)?.html === undefined) {
        if (equivalentModelData(withoutRenderHtml(previous.metadata as DocumentBlock['metadata']), next.metadata)) continue
      }
      if (!matchingBody(previous[name], next[name])) return false
    }
    return true
  }
  if (!matchingBody(before.blocks, after.blocks)) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
}
