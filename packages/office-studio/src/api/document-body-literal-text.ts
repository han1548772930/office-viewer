interface LiteralLineBreakSource {
  version: 1
  fingerprint: string
  entries: Array<{ offset: number; value: '\r' | '\n'; token: '\u2028' | '\u2060' }>
}

function fingerprint(text: string): string {
  let hash = 2166136261
  for (let offset = 0; offset < text.length; offset++) hash = Math.imul(hash ^ text.charCodeAt(offset), 16777619)
  return `${text.length}:${hash >>> 0}`
}

/** CR/LF are structural tokens in Univer's public body. U+2028 preserves an
 * inline line break and its UTF-16 positions; provenance restores its author form. */
export function encodeDocumentBodyLiteralText(text: string): { text: string; source?: LiteralLineBreakSource } {
  if (!/[\r\n]/u.test(text)) return { text }
  const entries: LiteralLineBreakSource['entries'] = []
  const encoded = text.replace(/\r\n|[\r\n]/gu, (value, offset: number) => {
    if (value === '\r\n') {
      entries.push({ offset, value: '\r', token: '\u2060' }, { offset: offset + 1, value: '\n', token: '\u2028' })
      return '\u2060\u2028'
    }
    entries.push({ offset, value: value as '\r' | '\n', token: '\u2028' })
    return '\u2028'
  })
  return { text: encoded, source: { version: 1, fingerprint: fingerprint(encoded), entries } }
}

export function decodeDocumentBodyLiteralText(text: string, value: unknown): string {
  if (value === undefined) return text
  const source = value as Partial<LiteralLineBreakSource> | null
  if (!source || source.version !== 1 || typeof source.fingerprint !== 'string' || !Array.isArray(source.entries)) {
    throw new TypeError('文档运行的换行来源无效。')
  }
  // A public consumer may edit the stream without updating our extension.
  // Stale provenance must never overwrite the edited text.
  if (source.fingerprint !== fingerprint(text)) return text
  const chunks: string[] = []
  let cursor = 0
  for (const entry of source.entries) {
    if (!entry || !Number.isSafeInteger(entry.offset) || entry.offset < cursor || entry.offset >= text.length
      || entry.token !== '\u2028' && entry.token !== '\u2060' || text[entry.offset] !== entry.token
      || entry.value !== '\r' && entry.value !== '\n') {
      throw new TypeError('文档运行的换行来源位置无效。')
    }
    chunks.push(text.slice(cursor, entry.offset), entry.value)
    cursor = entry.offset + 1
  }
  chunks.push(text.slice(cursor))
  return chunks.join('')
}
