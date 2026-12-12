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
