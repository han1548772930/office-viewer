/// <reference lib="webworker" />
import { compileDocumentMath } from './latex-mathjax'
import { LatexFormulaError } from './latex-parser'
import type { DocumentMathWorkerReply, DocumentMathWorkerRequest } from './latex-math-protocol'

const worker = self as unknown as DedicatedWorkerGlobalScope
worker.addEventListener('message', (event: MessageEvent<DocumentMathWorkerRequest>) => {
  const request = event.data, started = performance.now(), results: DocumentMathWorkerReply['results'] = []
  if (!request || typeof request.requestId !== 'string' || typeof request.unitId !== 'string') return
  let inputBytes = 0, outputBytes = 0
  const reply = (error?: DocumentMathWorkerReply['error']): void => worker.postMessage({
    protocolVersion: 2, requestId: request.requestId, unitId: request.unitId, baseRevision: request.baseRevision, kind: 'documentMath', results,
    metrics: { processed: results.length, inputBytes, outputBytes, structuredConversions: 2, elapsedMs: performance.now() - started }, ...(error ? { error } : {}) } satisfies DocumentMathWorkerReply)
  try {
    if (request.protocolVersion !== 2 || request.kind !== 'documentMath'
      || !Number.isSafeInteger(request.baseRevision) || request.baseRevision < 0 || !Array.isArray(request.items) || request.items.length > 128
      || !Number.isSafeInteger(request.maximumBytes) || request.maximumBytes < 0 || request.maximumBytes > 64 * 1024 * 1024) throw new Error('数学任务协议或预算无效。')
    for (const item of request.items) {
      if (!item || typeof item.key !== 'string' || typeof item.source !== 'string' || typeof item.display !== 'boolean' || item.key !== `${item.display ? 1 : 0}\0${item.source}`) throw new Error('数学输入身份无效。')
      inputBytes += item.source.length * 2
      if (inputBytes > 2 * 1024 * 1024) throw new Error('数学输入批次超过预算。')
      try {
        const vector = compileDocumentMath(item.source, item.display)
        outputBytes += vector.byteLength
        if (outputBytes > request.maximumBytes) throw new Error('数学任务结果超过内存预算。')
        results.push({ ...item, vector })
      } catch (error) {
        if (!(error instanceof LatexFormulaError)) throw error
        results.push({ ...item, error: { message: error.message, offset: error.offset } })
      }
    }
    reply()
  } catch (error) { results.length = 0; reply({ code: 'DOC_MATH_TASK_FAILED', message: error instanceof Error ? error.message : String(error) }) }
})
