interface PreviewSession<Request> {
  controller: AbortController
  pending?: Request
  running: boolean
  failed: boolean
  nextStart: number
  timer?: ReturnType<typeof setTimeout>
}

/** One native task and one replaceable pending transform, never one Worker per pointer frame. */
export function createPdfTransformPreview<Request, Result>(options: {
  render: (request: Request, signal: AbortSignal) => Promise<Result>
  apply: (request: Request, result: Result) => void
  discard?: (result: Result) => void
  clear: () => void
  failed: (reason: unknown) => void
  minimumInterval?: number
}) {
  const interval = options.minimumInterval ?? 125
  if (!Number.isFinite(interval) || interval < 0) throw new RangeError('Invalid PDF preview interval.')
  let session: PreviewSession<Request> | undefined
  let disposed = false
  const owns = (owner: PreviewSession<Request>) => session === owner && !disposed && !owner.controller.signal.aborted

  function schedule(owner: PreviewSession<Request>): void {
    if (!owns(owner) || owner.running || owner.failed || owner.pending === undefined || owner.timer !== undefined) return
    const remaining = owner.nextStart - Date.now()
    if (remaining > 0) {
      owner.timer = setTimeout(() => { owner.timer = undefined; schedule(owner) }, remaining)
    } else void render(owner)
  }

  async function render(owner: PreviewSession<Request>): Promise<void> {
    const request = owner.pending!
    owner.pending = undefined
    owner.running = true
    owner.nextStart = Date.now() + interval
    try {
      const result = await options.render(request, owner.controller.signal)
      if (owns(owner)) options.apply(request, result)
      else options.discard?.(result)
    } catch (reason) {
      if (owns(owner)) {
        owner.failed = true
        owner.pending = undefined
        options.clear()
        options.failed(reason)
      }
    } finally {
      owner.running = false
      schedule(owner)
    }
  }

  function cancel(): void {
    const previous = session
    session = undefined
    if (previous?.timer !== undefined) clearTimeout(previous.timer)
    previous?.controller.abort()
    options.clear()
  }

  return {
    request(value: Request): void {
      if (disposed) return
      const owner = session ??= { controller: new AbortController(), running: false, failed: false, nextStart: 0 }
      if (owner.failed) return
      owner.pending = value
      schedule(owner)
    },
    cancel,
    dispose(): void { disposed = true; cancel() },
  }
}
