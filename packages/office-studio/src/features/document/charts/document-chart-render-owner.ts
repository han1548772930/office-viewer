import type { DocumentModel } from '../../../domain/model'
import type { DocumentDrawingChartDTO } from '../../../domain/document-charts'
import type { DrawCommand } from '../../../rendering/contracts'
import { drawChartData } from '../../charts/chart-draw'
import { documentChartRenderInput } from './document-chart-render'
import { DocumentChartSettingsComputer } from './document-chart-settings'
import { documentChartPermissionTargets } from './document-chart-model'
import { resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import { estimateChartDataMemory, estimateChartFinalLayoutMemory } from '../../charts/chart-compute-memory'
import { assertChartPreparationMemory } from '../../charts/chart-compute-lifecycle'

export type DocumentChartRenderSources = ReadonlyMap<string, readonly DrawCommand[]>
interface ChartRenderEntry { signature: string; commands: DrawCommand[]; estimatedBytes: number }
interface WantedChart { chart: DocumentDrawingChartDTO; signature: string; userId?: string }
interface ChartRenderJob { id: string; signature: string; userId?: string; controller: AbortController; promise?: Promise<void> }
/** A single bounded preparation queue shares the existing typed Worker/Rust
 * algorithms. Canvas frames borrow prepared commands instead of rescanning
 * the embedded matrix or recalculating statistics on every blink/scroll. */
export class DocumentChartRenderOwner {
  private computer: DocumentChartSettingsComputer
  private cache = new Map<string, ChartRenderEntry>()
  private signatures = new WeakMap<object, { revision: number; signature: string }>()
  private nextSignature = 0
  private wanted = new Map<string, WantedChart>()
  private failed = new Map<string, string>()
  private failureReasons = new Map<string, unknown>()
  private active?: ChartRenderJob
  private model?: DocumentModel
  private permission?: DocumentPermissionContext
  private disposed = false
  private readonly changed: () => void;
  private readonly error: (message: string) => void;
  private readonly maximumBytes: number;
  constructor(changed: () => void, error: (message: string) => void, maximumBytes = 64 * 1024 * 1024) {
    this.changed = changed; this.error = error; this.maximumBytes = maximumBytes;

    this.computer = new DocumentChartSettingsComputer(maximumBytes)
  }
  sync(model: DocumentModel, charts: readonly DocumentDrawingChartDTO[], permission?: DocumentPermissionContext): void {
    if (this.disposed) return
    this.model = model; this.permission = permission
    const wanted = new Map<string, WantedChart>()
    for (const chart of charts) {
      if (chart.visible === false || !this.viewable(chart.id)) continue
      // Commands publish normalized chart authors, with a new object and an
      // incremented revision for updates. Keep an opaque owner generation;
      // signing the full embedded matrix would scan it on the UI thread.
      let author = this.signatures.get(chart)
      if (!author || author.revision !== chart.revision) { author = { revision: chart.revision, signature: String(++this.nextSignature) }; this.signatures.set(chart, author) }
      const { signature } = author
      wanted.set(chart.id, { chart, signature, userId: permission?.userId })
      if (this.cache.get(chart.id)?.signature !== signature) this.cache.delete(chart.id)
    }
    this.wanted = wanted
    for (const id of this.cache.keys()) if (!wanted.has(id)) this.cache.delete(id)
    for (const [id, signature] of this.failed) if (wanted.get(id)?.signature !== signature) { this.failed.delete(id); this.failureReasons.delete(id) }
    if (this.active && (wanted.get(this.active.id)?.signature !== this.active.signature || wanted.get(this.active.id)?.userId !== this.active.userId || !this.viewable(this.active.id))) this.active.controller.abort()
    this.pump()
  }
  private viewable(id: string): boolean {
    return !!this.model && (!this.permission || resolveDocumentPermission(this.model.permissionRules ?? [], this.permission, 'view', documentChartPermissionTargets(this.model, id)).allowed)
  }
  private pump(): void {
    if (this.disposed || this.active) return
    const target = [...this.wanted.values()].find(row => this.cache.get(row.chart.id)?.signature !== row.signature && this.failed.get(row.chart.id) !== row.signature)
    if (!target) return
    const controller = new AbortController(), job: ChartRenderJob = { id: target.chart.id, signature: target.signature, userId: target.userId, controller }
    this.active = job
    const current = () => {
      const wanted = this.wanted.get(job.id)
      if (this.disposed || controller.signal.aborted || this.active !== job || wanted?.signature !== job.signature || wanted.userId !== target.userId || !this.viewable(job.id)) throw new Error('文档图表绘制来源已变化。')
    }
    job.promise = this.computer.prepare(target.chart, controller.signal, current).then(async prepared => {
      current()
      if (!prepared.data) throw new Error('文档图表没有返回当前数据。')
      const input = documentChartRenderInput(target.chart), context = { signal: controller.signal, assertCurrent: current, memoryBudgetBytes: this.maximumBytes },
        dataBytes = await estimateChartDataMemory(prepared.data, context), retainedBytes = this.estimatedBytes
      assertChartPreparationMemory(retainedBytes + dataBytes + estimateChartFinalLayoutMemory(prepared.data, input, prepared.statistics ?? {}), context)
      const commands = drawChartData(prepared.data, input, {}, prepared.statistics)
      let estimatedBytes = commands.length * 256
      for (const command of commands) {
        if (command.kind === 'text') estimatedBytes += (command.text.length + command.font.length + command.color.length) * 2
        else if (command.kind === 'polygon') estimatedBytes += command.points.length * 48
        else if (command.kind === 'image') throw new TypeError('文档图表场景包含尚未计量的位图资源。')
      }
      current()
      if (commands.length > 500000 || estimatedBytes > this.maximumBytes) throw new RangeError('文档图表场景超过缓存预算。')
      let retained = [...this.cache.values()].reduce((bytes, row) => bytes + row.estimatedBytes, 0)
      for (const [id, entry] of this.cache) { if (retained + estimatedBytes <= this.maximumBytes) break; retained -= entry.estimatedBytes; this.cache.delete(id); const wanted = this.wanted.get(id); if (wanted) this.failed.set(id, wanted.signature); this.error('当前可见图表场景总量超过缓存预算。') }
      this.cache.set(job.id, { signature: job.signature, commands, estimatedBytes }); this.changed()
    }).catch(reason => {
      if (!controller.signal.aborted && !this.disposed && this.wanted.get(job.id)?.signature === job.signature) { this.failed.set(job.id, job.signature); this.failureReasons.set(job.id, reason); this.error(reason instanceof Error ? reason.message : String(reason)); this.changed() }
    }).finally(() => { if (this.active === job) this.active = undefined; this.pump() })
  }
  sources(): DocumentChartRenderSources { return new Map([...this.cache].map(([id, entry]) => [id, entry.commands])) }
  get estimatedBytes(): number { return [...this.cache.values()].reduce((bytes, row) => bytes + row.estimatedBytes, 0) }
  async ready(): Promise<void> {
    while (this.active) { await this.active.promise; if (this.disposed) throw new Error('文档图表绘制已释放。') }
    const missing = [...this.wanted].find(([id, row]) => this.cache.get(id)?.signature !== row.signature)
    if (missing) throw this.failureReasons.get(missing[0]) ?? new Error('文档图表尚无完整可绘制场景：' + missing[0])
  }
  clear(): void { this.active?.controller.abort(); this.wanted.clear(); this.cache.clear(); this.failed.clear(); this.failureReasons.clear(); this.signatures = new WeakMap(); this.model = undefined; this.permission = undefined }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.clear(); this.computer.dispose() }
}
