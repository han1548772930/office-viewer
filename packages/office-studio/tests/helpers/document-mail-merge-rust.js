import { readFile } from 'node:fs/promises'
import { initializeComputeWasm } from '../../src/compute/wasm.worker.ts'
import { executeDocumentMailMergeQueryPacket } from '../../src/features/document/services/document-mail-merge-query-packet.ts'
import { serializeWasmError } from '../../src/platform/wasm/task-protocol.ts'

let loaded
/** Unified verification builds matching compute artifacts first. Missing/old
 * WASM fails explicitly; no JavaScript predicate implementation replaces it. */
export function loadMailMergeQueryRust() {
  return loaded ??= (async () => {
    const js = new URL('../../../../public/compute/office_compute.js', import.meta.url)
    const wasm = new URL('../../../../public/compute/office_compute_bg.wasm', import.meta.url)
    const [module, bytes] = await Promise.all([import(/* @vite-ignore */ js.href), readFile(wasm)])
    const exports = module.initSync({ module: bytes })
    return initializeComputeWasm({ ...module, default: async () => exports,
      // Node has no web-sys Worker timer. The browser binding draft separately
      // checks compute_yield; this test host supplies the same macro-task boundary.
      compute_yield: () => new Promise(resolve => setTimeout(resolve, 0)) })
  })()
}
export async function executeMailMergeRustPacket(packet, check) {
  return executeDocumentMailMergeQueryPacket(packet, check, await loadMailMergeQueryRust())
}

export class MailMergeRustTestWorker {
  onmessage = null; onerror = null; onmessageerror = null
  terminate() { this.onmessage = null; this.onerror = null; this.onmessageerror = null }
  postMessage(packet, transfer) {
    const received = structuredClone(packet, { transfer })
    void executeMailMergeRustPacket(received, () => {}).then(result => {
      const data = structuredClone(result, { transfer: [result.indices.buffer] })
      this.onmessage?.({ data })
    }, error => this.onmessage?.({ data: { type: 'error', context: received.context,
      error: serializeWasmError(error, { code: 'MAIL_MERGE_QUERY_FAILED', message: 'Mail merge query failed' }) } }))
  }
}
