import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { documentStoredBlockHosts } from '../model/document-block-host'
import { documentBlockChildContainers } from '../model/document-structural-blocks'
import { documentDefaultStyle } from '../model/document-default-style'
import { runFont } from '../layout/document-text-layout'
import { DocumentWatermarkPreparationError, assertDocumentWatermarkPreparation, type DocumentWatermarkPreparationOptions } from '../watermark/document-watermark-preparation'

export interface DocumentOutputFontOptions extends DocumentWatermarkPreparationOptions { hostDocument?: Document; onProgress?(done: number, total: number): void }
/** Load every declared body/story/note font and its actual Unicode sample
 * before the shared layout computes line/page and anchor boundaries. */
export async function prepareDocumentOutputFonts(model: DocumentModel, options: DocumentOutputFontOptions): Promise<Document> {
  const check = () => assertDocumentWatermarkPreparation(options)
  check()
  const host = options.hostDocument ?? (typeof document !== 'undefined' ? document : undefined)
  if (!host?.fonts) throw new DocumentWatermarkPreparationError('EXPORT_FONT_PLATFORM_UNAVAILABLE', '文档输出需要浏览器字体与 Canvas 宿主。')
  const fonts = new Map<string, Set<string>>(), seen = new Set<DocumentBlock>(), defaults = documentDefaultStyle(model).text
  let visited = 0, characters = 0
  const add = (run: DocumentBlock['runs'][number], text = run.text) => {
    for (const font of new Set([runFont(run), ...(run.eastAsiaFontFamily ? [runFont(run, 1, run.eastAsiaFontFamily)] : [])])) {
      const sample = fonts.get(font) ?? new Set<string>()
      if (fonts.size >= 4096 && !fonts.has(font)) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '文档输出字体数量超过预算。')
      for (const character of text) if (!sample.has(character)) { sample.add(character); characters += character.length * 2 }
      if (sample.size > 65_536 || characters > options.maxWorkingBytes / 16) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '文档输出字体字符准备超过内存预算。')
      fonts.set(font, sample)
    }
  }
  const visit = (blocks: readonly DocumentBlock[], depth = 0) => {
    if (depth > 64) throw new DocumentWatermarkPreparationError('EXPORT_INVALID_INPUT', '文档输出块结构嵌套超过64层。')
    for (const block of blocks) {
      if (seen.has(block)) continue
      if (++visited > 250_000) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '文档输出块数量超过预算。')
      seen.add(block); for (const run of block.runs) add(run)
      for (const children of documentBlockChildContainers(block)) visit(children, depth + 1)
    }
  }
  visit(model.blocks); for (const { blocks } of documentStoredBlockHosts(model)) visit(blocks)
  add({ id: '', text: '汉字Aa😀', ...defaults })
  for (const section of Object.values(model.sectionHeaderFooters ?? {})) {
    for (const key of ['header', 'footer', 'firstPageHeader', 'firstPageFooter', 'evenPageHeader', 'evenPageFooter'] as const) {
      const content = section.storyContent?.[key]
      if (content?.runs) for (const run of content.runs) add(run)
      else add({ id: '', ...defaults, fontSize: 9, text: section[key] })
    }
    for (const field of section.pageFields ?? []) add({ id: '', ...defaults, fontSize: 9, ...field.textStyle, text: field.cachedResult ?? '1234567890' })
  }
  for (const kind of ['footnote', 'endnote'] as const) {
    const notes = kind === 'footnote' ? model.footnotes : model.endnotes
    for (const note of Object.values(notes ?? {})) for (const run of note.content?.runs ?? []) add(run)
    for (const key of ['separator', 'continuationSeparator', 'continuationNotice'] as const) for (const run of model.noteSettings?.[kind]?.[key]?.runs ?? []) add(run)
  }
  const wait = (promise: Promise<unknown>) => new Promise<void>((resolve, reject) => {
    let settled = false
    const release = () => { clearInterval(poll); options.signal?.removeEventListener('abort', abort) }
    const finish = (error?: unknown) => { if (settled) return; settled = true; release(); error === undefined ? resolve() : reject(error) }
    const verify = () => { try { check() } catch (error) { finish(error) } }
    const abort = () => finish(new DocumentWatermarkPreparationError('CANCELLED', '文档输出字体准备已取消。'))
    const poll = setInterval(verify, 50)
    options.signal?.addEventListener('abort', abort, { once: true })
    promise.then(() => { verify(); finish() }, error => finish(new DocumentWatermarkPreparationError('EXPORT_FONT_LOAD_FAILED', `文档字体加载失败：${String(error)}`)))
    verify()
  })
  let done = 0
  for (const [font, sample] of fonts) {
    check(); await wait(host.fonts.load(font, [...sample].join('') || '汉字Aa')); check()
    options.onProgress?.(++done, fonts.size); await new Promise<void>(resolve => setTimeout(resolve, 0))
  }
  await wait(host.fonts.ready); check(); return host
}
