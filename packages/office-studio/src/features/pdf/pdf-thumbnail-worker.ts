import { isWasmRecord, WasmProtocolError, type WasmTaskControl } from '../../platform/wasm/task-protocol.ts'

// The native protocol serializes requests. An aborted host-owned Worker may still be
// computing, so use a studio transport until its last response has drained.
const draining = new WeakSet<Worker>()

function drain(worker: Worker, requestId: string): void {
  draining.add(worker)
  const release = () => {
    clearTimeout(deadline)
    worker.removeEventListener('message', complete)
    worker.removeEventListener('error', release)
    worker.removeEventListener('messageerror', release)
    draining.delete(worker)
  }
  const complete = ({ data }: MessageEvent) => {
    if (isWasmRecord(data) && isWasmRecord(data.context) && data.context.requestId === requestId) release()
  }
  const deadline = setTimeout(release, 60_000)
  worker.addEventListener('message', complete)
  worker.addEventListener('messageerror', release)
  worker.addEventListener('error', release)
}

/** Borrow only the callbacks required by the one-task native client. The host owns
 * its Worker, including its onmessage properties and eventual termination. */
export function borrowPdfThumbnailWorker(worker: Worker): Worker | undefined {
  if (draining.has(worker)) return
  let pending: string | undefined, closed = false
  const message = (event: MessageEvent) => {
    const { data } = event
    if (!pending || !isWasmRecord(data) || !isWasmRecord(data.context) || data.context.requestId !== pending) return
    pending = undefined
    lease.onmessage?.(event)
  }
  const error = (event: ErrorEvent) => { pending = undefined; lease.onerror?.(event) }
  const unreadable = (event: MessageEvent) => { pending = undefined; lease.onmessageerror?.(event) }
  const lease = {
    onmessage: null, onerror: null, onmessageerror: null,
    postMessage(request: { context: WasmTaskControl }) {
      if (closed || pending) throw new WasmProtocolError('WORKER_OWNER_CLOSED', 'PDF thumbnail worker lease is unavailable.')
      pending = request.context.requestId
      try { worker.postMessage(request) } catch (reason) { pending = undefined; throw reason }
    },
    terminate() {
      if (closed) return
      closed = true
      worker.removeEventListener('message', message)
      worker.removeEventListener('error', error)
      worker.removeEventListener('messageerror', unreadable)
      if (pending) drain(worker, pending)
      pending = undefined
    },
  } as unknown as Worker
  worker.addEventListener('message', message)
  worker.addEventListener('error', error)
  worker.addEventListener('messageerror', unreadable)
  return lease
}
