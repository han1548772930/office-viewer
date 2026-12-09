import type { PdfContentObject } from './pdf-content-object-model.ts'
import type { PdfPage } from './pdf-page-plan.ts'

export interface PdfContentObjectDraftContext {
  owner: unknown
  pageId: string
  objectId: string
  revision: number
  width: number
  height: number
  rotation: PdfPage['rotation']
  object: PdfContentObject
}

/** Only normalized, immutable PDF model values enter this comparison. Shared
 * bodies and image records return immediately without serializing their data. */
function sameValue(before: unknown, after: unknown): boolean {
  if (Object.is(before, after)) return true
  if (!before || !after || typeof before !== 'object' || typeof after !== 'object') return false
  if (Array.isArray(before) !== Array.isArray(after)) return false
  const left = before as Record<string, unknown>, right = after as Record<string, unknown>
  const keys = Object.keys(left)
  return keys.length === Object.keys(right).length
    && keys.every(key => Object.hasOwn(right, key) && sameValue(left[key], right[key]))
}

/** Unrelated revisions may advance a draft. A changed author object or page
 * frame requires explicit reload; a different owner always starts fresh. */
export function pdfContentObjectDraftUpdate(before: PdfContentObjectDraftContext | undefined,
  after: PdfContentObjectDraftContext, dirty: boolean): 'reset' | 'retain' | 'conflict' {
  if (!before || !dirty || before.owner !== after.owner || before.pageId !== after.pageId || before.objectId !== after.objectId) return 'reset'
  return before.width === after.width && before.height === after.height && before.rotation === after.rotation
    && sameValue(before.object, after.object) ? 'retain' : 'conflict'
}
