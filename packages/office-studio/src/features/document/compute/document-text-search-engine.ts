import { createDocumentTextSearcher, assertDocumentTextSearchScope } from './document-text-matcher'
import { documentTextSearchEstimatedPeak, documentTextSearchString, type DocumentTextSearchProgress, type DocumentTextSearchRequest, type DocumentTextSearchResult } from './document-text-search-protocol'

/** Owns detached input buffers in the Worker. The main thread can terminate this
 * owner even while the regular expression or Unicode segmenter is synchronous. */
export function executeDocumentTextSearchBatch(request: DocumentTextSearchRequest,
  onProgress?: (progress: DocumentTextSearchProgress) => void): DocumentTextSearchResult {
  const started = performance.now(), search = createDocumentTextSearcher(request.query, request.options)
  const chunks: Uint32Array[] = [], chunkCapacity = Math.min(4096, request.maxResults)
  let chunk = new Uint32Array(chunkCapacity * 3), written = 0, count = 0, scannedTextUnits = 0, largest = 0, progressTime = started
  const totalTargets = request.scopes.length / 4
  const check = () => { if (Date.now() > request.deadline) throw new RangeError('查找任务已超过截止时间。') }
  check(); onProgress?.({ processedTargets: 0, totalTargets, scannedTextUnits: 0 })
  for (let index = 0; index < totalTargets; index++) {
    const [start, length, from, to] = request.scopes.subarray(index * 4, index * 4 + 4)
    const text = documentTextSearchString(request.text, start, length)
    assertDocumentTextSearchScope(text, from, to); largest = Math.max(largest, length)
    for (const range of search(text, from, to)) {
      if (count === request.maxResults) throw new RangeError('查找原始结果超过任务预算，请缩小范围或增加结果预算。')
      if (written === chunk.length) { chunks.push(chunk); chunk = new Uint32Array(chunkCapacity * 3); written = 0 }
      chunk.set([index, range.start, range.end], written); written += 3; count++
      if (count % 128 === 0) check()
    }
    scannedTextUnits += to - from; check()
    if (performance.now() - progressTime >= 16) { onProgress?.({ processedTargets: index + 1, totalTargets, scannedTextUnits }); progressTime = performance.now() }
  }
  chunks.push(chunk.subarray(0, written))
  const ranges = new Uint32Array(count * 3)
  let offset = 0
  for (const part of chunks) { ranges.set(part, offset); offset += part.length }
  onProgress?.({ processedTargets: totalTargets, totalTargets, scannedTextUnits }); check()
  const inputBytes = request.text.byteLength + request.scopes.byteLength
  return { ranges, metrics: { elapsedMs: performance.now() - started, execution: 'worker-js',
    boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0, rustBufferClones: 0, controlDtoConversions: 0, jsonConversions: 0 },
    transport: { inputTransfers: 2, inputBytes, outputTransfers: 1, outputBytes: ranges.byteLength, structuredResultMessages: 0 },
    preparation: { textBufferCopies: 1, textBufferCopyBytes: request.text.byteLength, descriptorBufferCopies: 1, descriptorBufferCopyBytes: request.scopes.byteLength },
    worker: { decodedTextCopyBytes: request.text.byteLength, resultAssemblyCopyBytes: ranges.byteLength,
      estimatedPeakBytes: documentTextSearchEstimatedPeak(request.text.length, totalTargets, largest, request.maxResults) } } }
}
