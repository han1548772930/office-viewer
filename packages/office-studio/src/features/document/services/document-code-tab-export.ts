import { DocBlockType, DocHostKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentCodeConfig, DocumentModel } from '../../../domain/model'
import { codeBlockData } from '../code-blocks/code-blocks'
import { documentCodeNativeDirection, documentCodeNativeTabSource, documentCodeTabFont, documentCodeTabRun, documentCodeTabRunFonts, documentCodeTabTextIdentity, type DocumentCodeTabMetric, type DocumentCodeTabMetrics } from '../code-blocks/document-code-tabs'
import { documentStoredBlockHosts } from '../model/document-block-host'
import { documentBlockChildContainers, isDocumentTextBlock } from '../model/document-structural-blocks'
import { measureDocumentParagraphLines } from '../layout/document-paragraph-layout'
import { createTextMeasurer, runFont } from '../layout/document-text-layout'

export class DocumentCodeTabExportError extends Error {
  readonly code: string;
  constructor(code: string, message: string) { super(message);
    this.code = code;
     this.name = 'DocumentCodeTabExportError' }
}
export interface DocumentCodeTabExportOptions {
  requestId: string; signal?: AbortSignal; deadline: number; isCurrent?: () => boolean
  maxWorkingBytes: number; hostDocument?: Document
}

function check(options: DocumentCodeTabExportOptions): void {
  if (options.signal?.aborted) throw new DocumentCodeTabExportError('CANCELLED', '代码字体准备已取消。')
  if (options.isCurrent?.() === false) throw new DocumentCodeTabExportError('EXPORT_STALE_RESULT', '文档已变化，代码字体准备结果已丢弃。')
  if (performance.now() >= options.deadline) throw new DocumentCodeTabExportError('EXPORT_TIMEOUT', 'Office 导出字体准备超时。')
}

/** Font loading is owned by the document export. Rejection/abort/deadline release all listeners. */
async function waitForFonts(promise: Promise<unknown>, options: DocumentCodeTabExportOptions): Promise<void> {
  check(options)
  await new Promise<void>((resolve, reject) => {
    let finished = false
    const release = () => { clearInterval(poll); clearTimeout(timeout); options.signal?.removeEventListener('abort', abort) }
    const finish = (error?: unknown) => { if (finished) return; finished = true; release(); error === undefined ? resolve() : reject(error) }
    const verify = () => { try { check(options) } catch (error) { finish(error) } }
    const abort = () => finish(new DocumentCodeTabExportError('CANCELLED', '代码字体准备已取消。'))
    const poll = setInterval(verify, 50)
    const timeout = setTimeout(verify, Math.max(0, options.deadline - performance.now()))
    options.signal?.addEventListener('abort', abort, { once: true })
    promise.then(() => finish(), error => finish(new DocumentCodeTabExportError('EXPORT_FONT_LOAD_FAILED', `代码字体加载失败：${String(error)}`)))
    verify()
  })
  check(options)
}

/** Only a derived export candidate receives metrics. Live content/history never receive them. */
export async function prepareDocumentCodeTabExport(model: DocumentModel, options: DocumentCodeTabExportOptions): Promise<DocumentModel> {
  check(options)
  const paragraphs: Array<{ block: DocumentBlock; code: DocumentCodeConfig }> = []
  const seen = new Set<DocumentBlock>(), ids = new Map<string, DocumentBlock>()
  let visited = 0, sourceBytes = 0
  const visit = (blocks: readonly DocumentBlock[], parentCode?: DocumentCodeConfig, depth = 0) => {
    if (depth > 64) throw new DocumentCodeTabExportError('EXPORT_INVALID_INPUT', '代码字体准备的文档嵌套超过 64 层。')
    for (const block of blocks) {
      if (seen.has(block)) continue
      seen.add(block)
      if (++visited > 100_000) throw new DocumentCodeTabExportError('WASM_MEMORY_LIMIT', '代码字体准备超过文档块预算。')
      const legacy = block.type === DocBlockType.Code ? undefined : codeBlockData(block)
      const code = block.type === DocBlockType.Code ? block.code : parentCode ?? (legacy ? { language: legacy.language,
        showLineNumbers: legacy.lineNumbers, tabSize: legacy.tabSize ?? 4, wrap: legacy.wrap ?? true } : undefined)
      if (code && isDocumentTextBlock(block) && documentCodeNativeDirection(block) !== 'rtl' && block.runs.some(run => run.text.includes('\t')) && !documentCodeNativeTabSource(block, code.tabSize)) {
        const previous = ids.get(block.id)
        // Serialized active/dormant note decorations can be aliases of one
        // native story. The Rust owner planner coalesces the same content.
        if (previous && JSON.stringify(previous) !== JSON.stringify(block)) throw new DocumentCodeTabExportError('EXPORT_INVALID_INPUT', '代码字体度量的段落 ID 拥有多个宿主。')
        if (!previous) {
          ids.set(block.id, block)
          sourceBytes += block.runs.reduce((sum, run) => sum + run.text.length * 2, 0)
          if (sourceBytes > options.maxWorkingBytes / 8) throw new DocumentCodeTabExportError('WASM_MEMORY_LIMIT', '代码字体度量超过工作内存预算。')
          paragraphs.push({ block, code })
        }
      }
      for (const children of documentBlockChildContainers(block)) visit(children, code, depth + 1)
    }
  }
  visit(model.blocks)
  const sections = new Map(['first', ...model.blocks.filter(block => block.type === DocBlockType.SectionBreak).map(block => block.id)].map((id, index) => [id, index]))
  for (const { host, blocks } of documentStoredBlockHosts(model)) {
    if (host.kind === DocHostKind.Story) {
      const index = sections.get(host.sectionId), section = model.sectionHeaderFooters?.[host.sectionId]
      const linked = !section || section.linkToPrevious === true
      if (index === undefined || index > 0 && (section?.storyLinkToPrevious?.[host.story] ?? linked)) continue
    }
    visit(blocks)
  }
  // Discard any untrusted/stale transient DTO supplied in an internal snapshot.
  const { officeCodeTabMetrics: _old, ...metadata } = model.metadata ?? {}
  if (!paragraphs.length) return model.metadata?.officeCodeTabMetrics === undefined ? model : { ...model, metadata }
  const host = options.hostDocument ?? (typeof document === 'undefined' ? undefined : document)
  if (!host?.fonts) throw new DocumentCodeTabExportError('EXPORT_FONT_PLATFORM_UNAVAILABLE', '代码 Tab 导出需要浏览器字体度量宿主。')
  const fonts = new Map<string, Set<string>>()
  const requestFont = (font: string, text: string) => {
    let sample = fonts.get(font)
    if (!sample) { sample = new Set([' ']); fonts.set(font, sample) }
    for (const point of text) sample.add(point)
  }
  for (const { block } of paragraphs) {
    check(options)
    for (const run of [documentCodeTabRun(documentCodeTabFont(block)), ...block.runs]) {
      requestFont(runFont(run), run.text)
      if (run.eastAsiaFontFamily) requestFont(runFont(run, 1, run.eastAsiaFontFamily), run.text || '中')
    }
  }
  for (const [font, sample] of fonts) {
    let loading: Promise<unknown>
    try { loading = host.fonts.load(font, [...sample].join('')) }
    catch (error) { throw new DocumentCodeTabExportError('EXPORT_FONT_LOAD_FAILED', `代码字体加载失败：${String(error)}`) }
    await waitForFonts(loading, options)
  }
  await waitForFonts(host.fonts.ready, options)
  let measurer: ReturnType<typeof createTextMeasurer>
  try { measurer = createTextMeasurer(host, true) }
  catch (error) { throw new DocumentCodeTabExportError('EXPORT_CANVAS_UNAVAILABLE', String(error)) }
  const entries: DocumentCodeTabMetric[] = []
  let stops = 0
  for (const [index, { block, code }] of paragraphs.entries()) {
    check(options)
    const font = documentCodeTabFont(block)
    if (!font.family.trim() || font.family.length > 4096 || !Number.isFinite(font.sizePt) || font.sizePt < 1 || font.sizePt > 4096
      || !Number.isInteger(code.tabSize) || code.tabSize < 1 || code.tabSize > 16) throw new DocumentCodeTabExportError('EXPORT_INVALID_INPUT', '代码 Tab 的字体或配置无效。')
    const measured = measurer.measure(' '.repeat(code.tabSize), runFont(documentCodeTabRun(font)))
    if (!Number.isFinite(measured) || measured <= 0) throw new DocumentCodeTabExportError('EXPORT_FONT_METRICS_INVALID', '浏览器未返回有效的代码空格宽度。')
    const advancePx = Math.max(1, Math.round(measured * 15)) / 15
    const paragraph = measureDocumentParagraphLines(block, undefined, Number.MAX_SAFE_INTEGER, measurer, undefined, { ...code, wrap: false })
    const extentPx = Math.max(advancePx, ...paragraph.lines.map(line => line.width)) + Math.max(0, paragraph.geometry.indent, paragraph.geometry.firstIndent) + advancePx
    const count = Math.ceil(extentPx / advancePx)
    stops += count
    if (!Number.isSafeInteger(count) || count > 16_384 || stops > 1_000_000 || stops * 128 > options.maxWorkingBytes / 4 || entries.length >= 100_000 || block.runs.length > 100_000) {
      throw new DocumentCodeTabExportError('WASM_MEMORY_LIMIT', '代码 Tab 停站超过写出工作内存预算。')
    }
    entries.push({ paragraphId: block.id, tabSize: code.tabSize, font, advancePx, extentPx, ...documentCodeTabTextIdentity(block), runFonts: documentCodeTabRunFonts(block) })
    if (index % 16 === 15) await waitForFonts(new Promise(resolve => setTimeout(resolve, 0)), options)
  }
  check(options)
  const metrics: DocumentCodeTabMetrics = { version: 1, source: { kind: 'canvas2d', id: options.requestId }, entries }
  return { ...model, metadata: { ...metadata, officeCodeTabMetrics: metrics } }
}
