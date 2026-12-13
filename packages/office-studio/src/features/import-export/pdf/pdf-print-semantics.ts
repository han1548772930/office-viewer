import { coveredPrintRuns } from './pdf-print-coverage.ts'
import type { RenderScene } from '../../../rendering/contracts.ts'
import type { ExportOutcome } from '../../../parser/export-contracts.ts'
import { WasmProtocolError, type WasmTaskMetrics } from '../../../platform/wasm/task-protocol.ts'
import { normalizedPdfUri, pdfLinkBounds } from '../../pdf/pdf-link-model.ts'
import { preparePdfOcrPage, type NativePdfOcrPage, type PdfOcrSpan } from '../../pdf/pdf-ocr-model.ts'
import { runNativePdf, type NativePdfWritePage } from '../../pdf/pdf-native-client.ts'
import type { OfficePdfOptions } from './pdf-options.ts'
import { nativePdfOutlineEdits } from '../../pdf/pdf-outline-model.ts'
import { nativePdfFormDesign } from '../../pdf/pdf-form-model.ts'
import { nativePdfDownload } from '../../pdf/pdf-download-model.ts'

/** Physical page order, including repeated headings and copies. Never walk source
 * cells or document runs outside the permission-filtered print product. */
export class PdfPrintSemantics {
  readonly plan: NativePdfWritePage[] = []
  readonly pages: NativePdfOcrPage[] = []
  private readonly usage = { spans: 0, bytes: 0 }
  private links = 0
  private linkBytes = 0
  private omitted = 0
  get estimatedBytes() { return this.usage.bytes * 2 + this.usage.spans * 160 + this.linkBytes + (this.plan.length + this.links) * 256 }

  collect(scene: RenderScene, width: number, height: number, options: OfficePdfOptions): void {
    if (!options.searchableText && !options.hyperlinks && !options.archive && !options.bookmarks && !options.formFields) return
    const sourceIndex = this.plan.length, spans: PdfOcrSpan[] = [], links: NonNullable<NativePdfWritePage['links']>[number][] = []
    if (sourceIndex >= 4000) throw new RangeError('含文字层或链接的 PDF 最多支持 4000 页。')
    if (!options.searchableText && !options.hyperlinks) {
      this.plan.push({ sourceIndex, width: width * .75, height: height * .75, rotation: 0 })
      return
    }
    const covered = coveredPrintRuns(scene, width, height)
    for (const commands of [scene.retainedBackground?.commands ?? [], scene.commands]) for (const command of commands) {
      const run = command.printedRun
      if (!run || !run.text.trim() || !options.searchableText && !run.href) continue
      const m = command.matrix, clip = command.clip
      const x = run.x + (m?.e ?? 0), y = run.y + (m?.f ?? 0), right = x + run.width, bottom = y + run.height
      // A clipped run can contain text outside the exported area. Only include
      // complete, upright runs, including translated frozen/print panes.
      if (covered.has(command) || command.localClip || m && (m.a !== 1 || m.d !== 1 || m.b !== 0 || m.c !== 0)
        || ![x, y, right, bottom].every(Number.isFinite) || run.width <= 0 || run.height <= 0
        || x < 0 || y < 0 || right > width || bottom > height
        || clip && (x < clip.x || y < clip.y || right > clip.x + clip.width || bottom > clip.y + clip.height)
        || /[\u0000-\u001f\u007f-\u009f]/u.test(run.text)) { this.omitted++; continue }
      const box = { x: x / width, y: y / height, width: run.width / width, height: run.height / height }
      if (options.searchableText) {
        if (spans.length >= 4096) throw new RangeError('PDF 单页文字数量超过写出预算。')
        spans.push({ ...box, text: run.text, line: spans.length, order: 0 })
      }
      if (options.hyperlinks && run.href) {
        const url = normalizedPdfUri(run.href)
        if (!url) { this.omitted++; continue }
        if (links.length >= 4096 || ++this.links > 16_000 || (this.linkBytes += url.length * 2) > 4194304) throw new RangeError('PDF 链接超过写出预算。')
        links.push({ id: `print-${sourceIndex}-${links.length}`, bounds: pdfLinkBounds(box, 0), target: { kind: 'uri', url } })
      }
    }
    if (spans.length) this.pages.push(preparePdfOcrPage(spans, sourceIndex, 0, this.usage))
    this.plan.push({ sourceIndex, width: width * 0.75, height: height * 0.75, rotation: 0, ...(links.length ? { links } : {}) })
  }

  outputPlan(options: OfficePdfOptions) {
    const pages = this.plan.map(({ sourceIndex, width, height, rotation }, i) => ({ id: String(i + 1), sourceIndex, width, height, rotation }))
    const edits = options.bookmarks && nativePdfOutlineEdits(options.bookmarks.map(({ page, title, destination }, index) => ({
      kind: 'add', id: `office-outline-print-${index + 1}`, parentId: null, index, title, destination, pageId: String(page),
    })), pages)
    const design = options.formFields && nativePdfFormDesign({ fields: options.formFields }, pages)
    const archive = options.archive && nativePdfDownload('pdfa', pages, {})
    return { edits, design, archive, plan: pages.map(({ id: _, ...page }) => page) }
  }

  async apply(outcome: ExportOutcome, worker: () => Worker, signal: AbortSignal | undefined, deadline: number, check: () => void,
    options: OfficePdfOptions = {}, title = 'PDF'): Promise<ExportOutcome> {
    if (this.omitted) outcome.warnings.push({ code: 'PDF_PARTIAL_SEMANTICS', message: `${this.omitted} 个裁切或不支持的文字及链接片段仅保留打印外观。` })
    if (!this.pages.length && !this.links && !options.archive && !options.bookmarks && !options.formFields) return outcome
    const { edits, design, archive, plan } = this.outputPlan(options)
    const { context, metrics } = outcome, { unitId, baseRevision } = context
    const controller = new AbortController(), timeout = setTimeout(() => controller.abort(), Math.max(0, deadline - performance.now()))
    const started = performance.now()
    const onMetrics = (extra: WasmTaskMetrics) => {
      metrics.elapsedMs += extra.elapsedMs
      for (const key of Object.keys(metrics.boundary) as (keyof typeof metrics.boundary)[]) metrics.boundary[key] += extra.boundary[key]
      for (const key of Object.keys(metrics.transport) as (keyof typeof metrics.transport)[]) metrics.transport[key] += extra.transport[key]
    }
    try {
      const scoped = signal ? AbortSignal.any([signal, controller.signal]) : controller.signal
      let bytes = outcome.bytes as Uint8Array<ArrayBuffer>
      const next = () => {
        check(); scoped.throwIfAborted()
        if (performance.now() >= deadline) throw new WasmProtocolError('CANCELLED', 'PDF 导出超时。')
        const remaining = context.budget.maxWorkingBytes - 2 * (bytes.byteLength + this.estimatedBytes)
          - (bytes === outcome.bytes ? 0 : outcome.bytes.byteLength)
        if (remaining <= 0) throw new WasmProtocolError('WASM_MEMORY_LIMIT', 'PDF 页面与导出数据超过共同内存预算。')
        const source = new Blob([bytes], { type: 'application/pdf' })
        const counter = metrics.intermediateBlobs ??= { copies: 0, bytes: 0 }
        counter.copies++; counter.bytes += source.size
        return { source, task: { signal: scoped, budget: { ...context.budget, maxWorkingBytes: remaining }, onMetrics } }
      }
      if (this.pages.length || this.links) {
        const { source, task } = next()
        bytes = this.pages.length
          ? await runNativePdf(worker, unitId, baseRevision, { type: 'ocr', source, plan: this.plan, pages: this.pages }, task)
          : await runNativePdf(worker, unitId, baseRevision, { type: 'write', source, plan: this.plan }, task)
      }
      if (edits) {
        const { source, task } = next()
        bytes = await runNativePdf(worker, unitId, baseRevision, { type: 'outline', source, plan, edits }, task)
      }
      if (design) {
        const { source, task } = next()
        bytes = await runNativePdf(worker, unitId, baseRevision, { type: 'formDesign', source, plan, design }, task)
      }
      if (archive) {
        const { source, task } = next()
        bytes = await runNativePdf(worker, unitId, baseRevision, { type: 'download', source, plan, output: { ...archive, title } }, task)
      }
      check(); scoped.throwIfAborted()
      metrics.totalMs = (metrics.totalMs ?? 0) + performance.now() - started
      return { ...outcome, bytes }
    } finally { clearTimeout(timeout) }
  }
}
