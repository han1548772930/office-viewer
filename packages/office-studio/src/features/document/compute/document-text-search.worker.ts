import { serializeWasmError } from '../../../platform/wasm/task-protocol'
import { requireDocumentTextSearchRequest } from './document-text-search-protocol'
import { executeDocumentTextSearchBatch } from './document-text-search-engine'

self.onmessage = (event: MessageEvent<unknown>) => {
  let request: ReturnType<typeof requireDocumentTextSearchRequest> | undefined
  try {
    request = requireDocumentTextSearchRequest(event.data)
    const result = executeDocumentTextSearchBatch(request, progress => self.postMessage({ type: 'progress', context: request!.context, progress }))
    self.postMessage({ type: 'success', context: request.context, ...result }, { transfer: [result.ranges.buffer] })
  } catch (error) {
    self.postMessage({ type: request ? 'error' : 'protocol-error', ...(request ? { context: request.context } : {}),
      error: serializeWasmError(error, { code: 'DOCUMENT_SEARCH_FAILED', message: error instanceof Error ? error.message : String(error) }) })
  }
}
