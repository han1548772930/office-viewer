/** ONLYOFFICE sdkjs/cell/sdk-all.js (99dbe255, 10563–10572): schedule the
 * next automatic external-reference update after the previous one settles.
 * Adapted to instance-owned commands, cancellation and authorized sources. */
export const WORKBOOK_EXTERNAL_LINK_REFRESH_INTERVAL = 30_000

export interface ExternalLinkRefreshTarget {
  unitId: string
  /** Source catalog, principal and permission identity; excludes cache values. */
  key: string
  owner: unknown
}
export interface ExternalLinkRefreshState {
  unitId: string
  status: 'running' | 'updated' | 'unchanged' | 'cancelled' | 'failed'
  error?: string
}
export interface ExternalLinkRefreshHost {
  busy(unitId: string): boolean
  refresh(target: ExternalLinkRefreshTarget, signal: AbortSignal): Promise<boolean>
  state(state: ExternalLinkRefreshState): void
}

/** One serial queue per instance. Editing a workbook does not postpone its
 * timer; changing its source, provider or permission identity cancels the old
 * request. No document/URI is loaded outside the existing command boundary. */
export class WorkbookExternalLinkRefresh {
  private targets = new Map<string, ExternalLinkRefreshTarget>()
  private timer: ReturnType<typeof setTimeout> | undefined
  private running: { target: ExternalLinkRefreshTarget; controller: AbortController } | undefined
  private draining = false
  private disposed = false

  private readonly host: ExternalLinkRefreshHost
  private readonly intervalMs: number
  constructor(host: ExternalLinkRefreshHost, intervalMs = WORKBOOK_EXTERNAL_LINK_REFRESH_INTERVAL) {
    this.host = host
    this.intervalMs = intervalMs

    if (!Number.isSafeInteger(intervalMs) || intervalMs < 0 || intervalMs > 2_147_483_647) throw new TypeError('外部链接刷新间隔无效。')
  }

  synchronize(targets: readonly ExternalLinkRefreshTarget[]): void {
    if (this.disposed) return
    const next = new Map<string, ExternalLinkRefreshTarget>()
    for (const target of targets) {
      const old = this.targets.get(target.unitId)
      next.set(target.unitId, old?.key === target.key && old.owner === target.owner ? old : target)
    }
    this.targets = next
    if (this.running && next.get(this.running.target.unitId) !== this.running.target) this.running.controller.abort()
    if (!next.size && this.timer !== undefined) { clearTimeout(this.timer); this.timer = undefined }
    this.schedule()
  }

  dispose(): void {
    if (this.disposed) return
    this.disposed = true
    if (this.timer !== undefined) clearTimeout(this.timer)
    this.timer = undefined; this.targets.clear(); this.running?.controller.abort()
  }

  private schedule(): void {
    if (this.disposed || !this.intervalMs || !this.targets.size || this.draining || this.timer !== undefined) return
    this.timer = setTimeout(() => { this.timer = undefined; void this.drain() }, this.intervalMs)
  }

  private async drain(): Promise<void> {
    this.draining = true
    try {
      for (const target of [...this.targets.values()]) {
        if (this.disposed) break
        if (this.targets.get(target.unitId) !== target || this.host.busy(target.unitId)) continue
        const controller = new AbortController()
        this.running = { target, controller }
        try {
          this.host.state({ unitId: target.unitId, status: 'running' })
          controller.signal.throwIfAborted()
          const changed = await this.host.refresh(target, controller.signal)
          if (!this.disposed) this.host.state({ unitId: target.unitId,
            status: controller.signal.aborted ? 'cancelled' : changed ? 'updated' : 'unchanged' })
        } catch (error) {
          if (!this.disposed) this.host.state({ unitId: target.unitId, status: controller.signal.aborted ? 'cancelled' : 'failed',
            ...(!controller.signal.aborted ? { error: error instanceof Error ? error.message : String(error) } : {}) })
        } finally { this.running = undefined }
      }
    } finally { this.draining = false; this.schedule() }
  }
}
