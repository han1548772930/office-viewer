import type { DocumentModel } from '../../../domain/model'
import type { DocumentDrawingChartDTO } from '../../../domain/document-charts'
import type { DrawCommand } from '../../../rendering/contracts'
import { prepareDocumentChartContent, type DocumentChartContentFrame, type DocumentChartHoverContent } from './document-chart-content'
import type { ChartVector } from '../../charts/chart-geometry'
import { documentChartRenderInput } from './document-chart-render'
import { DocumentChartSettingsComputer } from './document-chart-settings'
import { documentChartPermissionTargets } from './document-chart-model'
import { resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import { estimateChartDataMemory, estimateChartFinalLayoutMemory } from '../../charts/chart-compute-memory'
import { assertChartPreparationMemory } from '../../charts/chart-compute-lifecycle'
import type { ChartRenderTheme } from '../../charts/chart-theme'
import type { ChartThemeRegistry } from '../../charts/chart-theme-registry'
import type { OfficeComputeClient, ComputeClientOptions } from '../../../compute/client'

export type DocumentChartRenderSources = ReadonlyMap<string, readonly DrawCommand[]>
interface ChartRenderEntry { signature: string; frame: DocumentChartContentFrame; commands: DrawCommand[]; estimatedBytes: number }
export interface DocumentChartHoverSource extends DocumentChartHoverContent { source: readonly DrawCommand[] }
interface WantedChart { chart: DocumentDrawingChartDTO; theme: ChartRenderTheme; signature: string; userId?: string }
interface ChartRenderJob { id: string; signature: string; epoch: number; userId?: string; controller: AbortController; promise?: Promise<void> }
const defaultRenderTheme: ChartRenderTheme = Object.freeze({})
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
  private themes?: ChartThemeRegistry
  private themeRevision = 0
  private renderTheme: ChartRenderTheme = defaultRenderTheme
  private epoch = 0
  private disposed = false
  private readonly changed: () => void;
  private readonly error: (message: string) => void;
  private readonly maximumBytes: number;
  constructor(changed: () => void, error: (message: string) => void, maximumBytes = 64 * 1024 * 1024,
    computeFactory?: (options: ComputeClientOptions) => OfficeComputeClient) {
    this.changed = changed; this.error = error; this.maximumBytes = maximumBytes;

    this.computer = new DocumentChartSettingsComputer(maximumBytes, computeFactory)
  }
  sync(model: DocumentModel, charts: readonly DocumentDrawingChartDTO[], permission?: DocumentPermissionContext, themes?: ChartThemeRegistry, renderTheme: ChartRenderTheme = defaultRenderTheme): void {
    if (this.disposed) return
    const themeRevision = themes?.revision.value ?? 0
    if (this.themes !== themes || this.themeRevision !== themeRevision || this.renderTheme !== renderTheme) this.clear()
    this.themes = themes; this.themeRevision = themeRevision
    this.renderTheme = renderTheme
    this.model = model; this.permission = permission
    const wanted = new Map<string, WantedChart>()
    for (const chart of charts) {
      if (chart.visible === false || !this.viewable(chart.id)) continue
      // Commands publish normalized chart authors, with a new object and an
      // incremented revision for updates. Keep an opaque owner generation;
      // signing the full embedded matrix would scan it on the UI thread.
      let author = this.signatures.get(chart)
      if (!author || author.revision !== chart.revision) { author = { revision: chart.revision, signature: String(++this.nextSignature) }; this.signatures.set(chart, author) }
      const signature = JSON.stringify([this.epoch, model.id, permission?.userId, author.signature]), resolved = themes?.resolve(chart, renderTheme) ?? { chart, theme: renderTheme }
      wanted.set(chart.id, { ...resolved, signature, userId: permission?.userId })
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
  private themeCurrent(): boolean { return this.themeRevision === (this.themes?.revision.value ?? 0) }
  private pump(): void {
    if (this.disposed || this.active || !this.themeCurrent()) return
    const target = [...this.wanted.values()].find(row => this.cache.get(row.chart.id)?.signature !== row.signature && this.failed.get(row.chart.id) !== row.signature)
    if (!target) return
    const controller = new AbortController(), job: ChartRenderJob = { id: target.chart.id, signature: target.signature, epoch: this.epoch, userId: target.userId, controller }
    this.active = job
    const current = () => {
      const wanted = this.wanted.get(job.id)
      if (this.disposed || controller.signal.aborted || this.active !== job || job.epoch !== this.epoch || !this.themeCurrent() || wanted?.signature !== job.signature || wanted.userId !== target.userId || this.permission?.userId !== job.userId || !this.viewable(job.id)) throw new Error('文档图表绘制来源已变化。')
    }
    job.promise = this.computer.prepare(target.chart, controller.signal, current, this.model?.id).then(async prepared => {
      current()
      if (!prepared.data) throw new Error('文档图表没有返回当前数据。')
      const input = documentChartRenderInput(target.chart), context = { signal: controller.signal, assertCurrent: current, memoryBudgetBytes: this.maximumBytes },
        dataBytes = await estimateChartDataMemory(prepared.data, context)
      const finalLayoutBytes = estimateChartFinalLayoutMemory(prepared.data, input, prepared.statistics ?? {})
      let retainedBytes = this.estimatedBytes
      const reserveMemory = (bytes: number) => {
        current(); assertChartPreparationMemory(bytes, context)
        if (retainedBytes + bytes > this.maximumBytes) {
          retainedBytes = this.estimatedBytes
          let changed = false
          for (const [id, entry] of this.cache) {
            if (retainedBytes + bytes <= this.maximumBytes) break
            retainedBytes -= entry.estimatedBytes; this.cache.delete(id); changed = true
            const wanted = this.wanted.get(id)
            if (wanted) {
              this.failed.set(id, wanted.signature)
              this.failureReasons.set(id, new RangeError('当前可见图表场景总量超过缓存预算。'))
            }
            this.error('当前可见图表场景总量超过缓存预算。')
            current()
          }
          if (changed) this.changed()
        }
        current(); assertChartPreparationMemory(retainedBytes + bytes, context)
      }
      reserveMemory(dataBytes + finalLayoutBytes)
      const frame = prepareDocumentChartContent(prepared.data, input, target.theme, prepared.statistics,
        { ...context, memoryBudgetBytes: Math.max(1, this.maximumBytes - dataBytes - finalLayoutBytes),
          reserveMemory: bytes => reserveMemory(dataBytes + finalLayoutBytes + bytes) }), commands = frame.commands,
        derivedBytes = frame.data === prepared.data ? 0 : await estimateChartDataMemory(frame.data, context)
      let estimatedBytes = dataBytes + derivedBytes + finalLayoutBytes
        + frame.estimatedInteractionBytes + commands.length * 256
      for (const command of commands) {
        if (command.kind === 'text') estimatedBytes += (command.text.length + command.font.length + command.color.length) * 2
        else if (command.kind === 'polygon') estimatedBytes += command.points.length * 48
        else if (command.kind === 'image') throw new TypeError('文档图表场景包含尚未计量的位图资源。')
      }
      current()
      if (commands.length > 500000 || estimatedBytes > this.maximumBytes) throw new RangeError('文档图表场景超过缓存预算。')
      reserveMemory(estimatedBytes)
      this.cache.set(job.id, { signature: job.signature, frame, commands, estimatedBytes }); this.changed()
    }).catch(reason => {
      if (!controller.signal.aborted && !this.disposed && job.epoch === this.epoch && this.themeCurrent() && this.wanted.get(job.id)?.signature === job.signature) { this.failed.set(job.id, job.signature); this.failureReasons.set(job.id, reason); this.error(reason instanceof Error ? reason.message : String(reason)); this.changed() }
    }).finally(() => { if (this.active === job) this.active = undefined; this.pump() })
  }
  sources(): DocumentChartRenderSources { return this.themeCurrent() ? new Map([...this.cache].filter(([id, entry]) => this.wanted.get(id)?.signature === entry.signature && this.wanted.get(id)?.userId === this.permission?.userId && this.viewable(id)).map(([id, entry]) => [id, entry.commands])) : new Map() }
  contentAt(id: string, point: ChartVector): DocumentChartHoverSource | undefined {
    const entry = this.cache.get(id)
    if (this.disposed || !this.themeCurrent() || !entry || this.wanted.get(id)?.signature !== entry.signature || this.wanted.get(id)?.userId !== this.permission?.userId || !this.viewable(id)) return
    return { ...entry.frame.contentAt(point), source: entry.commands }
  }
  get estimatedBytes(): number { return [...this.cache.values()].reduce((bytes, row) => bytes + row.estimatedBytes, 0) }
  async ready(): Promise<void> {
    while (this.active) { await this.active.promise; if (this.disposed) throw new Error('文档图表绘制已释放。') }
    if (!this.themeCurrent()) throw new Error('文档图表主题已变化，请重新准备绘制场景。')
    const missing = [...this.wanted].find(([id, row]) => this.cache.get(id)?.signature !== row.signature)
    if (missing) throw this.failureReasons.get(missing[0]) ?? new Error('文档图表尚无完整可绘制场景：' + missing[0])
  }
  clear(): void { this.epoch++; this.active?.controller.abort(); this.wanted.clear(); this.cache.clear(); this.failed.clear(); this.failureReasons.clear(); this.signatures = new WeakMap(); this.model = undefined; this.permission = undefined; this.themes = undefined; this.themeRevision = 0 }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.clear(); this.computer.dispose() }
}
