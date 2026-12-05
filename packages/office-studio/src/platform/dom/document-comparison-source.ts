export const documentComparisonInputBudget = 16 * 1024 * 1024

export function documentComparisonUrl(source: string): URL {
  let url: URL
  try { url = new URL(source.trim()) } catch { throw new TypeError('请输入完整的 HTTP 或 HTTPS 文档地址。') }
  if ((url.protocol !== 'http:' && url.protocol !== 'https:') || url.username || url.password) {
    throw new TypeError('修订稿地址必须使用 HTTP 或 HTTPS，且不能包含账户信息。')
  }
  url.hash = ''
  return url
}

export function assertDocumentComparisonFile(file: File): void {
  if (!file || typeof file.arrayBuffer !== 'function' || typeof file.name !== 'string' || !/\.docx$/i.test(file.name)) {
    throw new TypeError('请选择 DOCX 文档。')
  }
  if (!Number.isSafeInteger(file.size) || file.size < 1 || file.size > documentComparisonInputBudget) {
    throw new RangeError('修订稿为空或超过 16 MiB 文件预算。')
  }
}

/** Browser CORS applies. Use the existing parser independently of whether the
 * network serves a generic MIME type or an extensionless download path. */
export async function fetchDocumentComparisonFile(url: URL, signal: AbortSignal, current: () => void): Promise<File> {
  current()
  const response = await fetch(url, { signal, credentials: 'omit', referrerPolicy: 'no-referrer' })
  if (!response.ok || !response.body) {
    await response.body?.cancel().catch(() => {})
    current()
    throw new Error(`无法下载修订稿（HTTP ${response.status}）。`)
  }
  const reader = response.body.getReader(), chunks: Uint8Array<ArrayBuffer>[] = []
  let size = 0
  try {
    current()
    if (Number(response.headers.get('Content-Length')) > documentComparisonInputBudget) throw new RangeError('修订稿超过 16 MiB 文件预算。')
    for (;;) {
      current(); const next = await reader.read(); current()
      if (next.done) break
      size += next.value.byteLength
      if (size > documentComparisonInputBudget) throw new RangeError('修订稿超过 16 MiB 文件预算。')
      chunks.push(next.value as Uint8Array<ArrayBuffer>)
    }
    let name = url.pathname.split('/').at(-1) ?? ''
    try { name = decodeURIComponent(name) } catch { /* A literal percent is valid in a path. */ }
    name = name.replace(/[\\/\u0000-\u001f]/gu, '_')
    const file = new File(chunks, name.length <= 255 && /\.docx$/i.test(name) ? name : 'comparison.docx',
      { type: response.headers.get('Content-Type') ?? '' })
    assertDocumentComparisonFile(file)
    return file
  } finally { await reader.cancel().catch(() => {}); reader.releaseLock() }
}
