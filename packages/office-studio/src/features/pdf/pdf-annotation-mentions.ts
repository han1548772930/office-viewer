import { PdfAnnotationType } from './pdf-kinds.ts'
import type { PdfPage } from './pdf-page-plan.ts'
import type { OfficeDirectoryMember } from '../collaboration/office-external-access.ts'

/** Start is a UTF-16 offset in Contents. A PDF author display name has no intrinsic account ID. */
export interface PdfAnnotationMention {
  readonly start: number
  readonly label: string
  readonly userId?: string
}

const encoder = new TextEncoder()
const invalid = /[\u0000-\u001f\u007f-\u009f\u2028\u2029\ud800-\udfff]/u

export function normalizePdfMentions(content: string, input?: readonly PdfAnnotationMention[]): readonly PdfAnnotationMention[] | undefined {
  if (input === undefined) return
  if (!Array.isArray(input) || input.length > 64) throw new TypeError('Invalid PDF mention list.')
  if (!input.length) return
  let end = 0
  const result: PdfAnnotationMention[] = []
  for (const item of input) {
    if (!item || !Number.isSafeInteger(item.start) || item.start < end || typeof item.label !== 'string'
      || !item.label.startsWith('@') || !item.label.slice(1).trim() || invalid.test(item.label)
      || item.label.length > 1024 || encoder.encode(item.label).length > 1024 || !content.startsWith(item.label, item.start)
      || item.userId !== undefined && (typeof item.userId !== 'string' || !item.userId.trim() || invalid.test(item.userId)
        || item.userId.length > 256 || encoder.encode(item.userId).length > 256)) throw new TypeError('Invalid PDF mention range or identity.')
    result.push(Object.freeze({ start: item.start, label: item.label, ...(item.userId !== undefined && { userId: item.userId }) }))
    end = item.start + item.label.length
  }
  return Object.freeze(result)
}

export function pdfMentionBytes(mentions?: readonly PdfAnnotationMention[]): number {
  return mentions?.reduce((sum, item) => sum + encoder.encode(item.label).length + encoder.encode(item.userId ?? '').length, 0) ?? 0
}

export function pdfReplyPrefix(author: string): { content: string; mentions: readonly PdfAnnotationMention[] } | undefined {
  const label = `@${author.trim()}`
  if (label.length < 2 || invalid.test(label) || encoder.encode(label).length > 1024) return
  return { content: `${label} `, mentions: [{ start: 0, label }] }
}

/** Keep identities outside one edited span. Never attach them to matching text inside a replacement. */
export function retainPdfMentions(before: string, after: string, mentions?: readonly PdfAnnotationMention[]): readonly PdfAnnotationMention[] | undefined {
  if (!mentions?.length || before === after) return mentions
  let left = 0, right = 0
  const limit = Math.min(before.length, after.length)
  while (left < limit && before[left] === after[left]) left++
  while (right < limit - left && before[before.length - right - 1] === after[after.length - right - 1]) right++
  const result: PdfAnnotationMention[] = []
  for (const item of mentions) {
    if (item.start + item.label.length <= left) result.push(item)
    else if (item.start >= before.length - right) result.push({ ...item, start: item.start + after.length - before.length })
  }
  return result.length ? result : undefined
}

export function pdfMentionRuns(content: string, mentions?: readonly PdfAnnotationMention[]) {
  const runs: { text: string; mention: boolean }[] = []
  let offset = 0
  for (const item of mentions ?? []) {
    if (offset < item.start) runs.push({ text: content.slice(offset, item.start), mention: false })
    runs.push({ text: item.label, mention: true })
    offset = item.start + item.label.length
  }
  if (offset < content.length) runs.push({ text: content.slice(offset), mention: false })
  return runs
}

export interface PdfMentionNotice { readonly pageId: string; readonly annotationId: string }

export function pdfMentionKey(pageId: string, annotationId: string): string {
  return JSON.stringify([pageId, annotationId])
}

/** Only explicit user IDs count. A repeated mention in a single comment has one destination. */
export function pdfMentionTargets(pages: readonly PdfPage[], userId: string): Map<string, PdfMentionNotice> {
  const result = new Map<string, PdfMentionNotice>()
  for (const page of pages) for (const note of page.annotations ?? []) {
    if (note.kind !== PdfAnnotationType.TEXT || note.reviewState || note.visible === false || !note.mentions?.some(mention => mention.userId === userId)) continue
    result.set(pdfMentionKey(page.id, note.id), Object.freeze({ pageId: page.id, annotationId: note.id }))
  }
  return result
}

export function pdfMentionQuery(content: string, caret: number, mentions: readonly PdfAnnotationMention[]) {
  if (!Number.isSafeInteger(caret) || caret < 0 || caret > content.length) return
  // The search counts code points, while textarea offsets count UTF-16 units.
  const match = /@([^@\s]{0,128})$/u.exec(content.slice(Math.max(0, caret - 257), caret))
  if (!match || invalid.test(match[1]!)) return
  const start = caret - match[0].length
  if (mentions.some(x => start < x.start + x.label.length && x.start < caret)) return
  return { start, search: match[1]! }
}

/** Keep a conflicting identity unavailable for the remainder of the query. */
export function appendMentionMembers(users: Map<string, OfficeDirectoryMember | null>, page: readonly OfficeDirectoryMember[]) {
  for (const member of page) {
    const previous = users.get(member.userId)
    if (previous === null) continue
    if (!member.available || previous && (previous.displayName !== member.displayName || previous.external !== member.external)) {
      users.set(member.userId, null)
    } else if (!previous) users.set(member.userId, member)
  }
  return [...users.values()].filter((value): value is OfficeDirectoryMember => value !== null)
}

export function insertPdfMention(content: string, mentions: readonly PdfAnnotationMention[], start: number, end: number,
  member: { userId: string; displayName: string }) {
  if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end < start || end > content.length
    || [start, end].some(i => /[\ud800-\udbff]/.test(content.charAt(i - 1)) && /[\udc00-\udfff]/.test(content.charAt(i)))) {
    throw new RangeError('无效的批注选区。')
  }
  const label = `@${member.displayName.trim() || member.userId}`
  const text = label + ' ', next = content.slice(0, start) + text + content.slice(end)
  if (next.length > Math.max(16000, content.length)) throw new RangeError('批注内容过长。')
  const ranges = [...mentions.filter(x => x.start + x.label.length <= start), { start, label, userId: member.userId },
    ...mentions.filter(x => x.start >= end).map(x => ({ ...x, start: x.start + text.length - (end - start) }))]
  return { content: next, caret: start + text.length, mentions: normalizePdfMentions(next, ranges)! }
}
