import { DOCUMENT_NOTE_KINDS, documentNotesByKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { documentStoredBlockHosts } from '../model/document-block-host'
import { documentBlockChildContainers } from '../model/document-structural-blocks'
import { documentDefaultStyle } from '../model/document-default-style'
import { runFont } from '../layout/document-text-layout'
import { DocumentWatermarkPreparationError, assertDocumentWatermarkPreparation, type DocumentWatermarkPreparationOptions } from '../watermark/document-watermark-preparation'
import type { SheetShapeData, SheetShapeText } from '../../../domain/sheet-shapes'
import type { ChartFontOptions } from '../../../domain/model'
import { sheetShapeTextBlocks } from '../../sheet-shapes/sheet-shape-text-model'
import { chartFont } from '../../charts/chart-geometry'
import { chartTitleFont } from '../../charts/chart-titles'

export interface DocumentOutputFontOptions extends DocumentWatermarkPreparationOptions { hostDocument?: Document; resolveFont?(font: string): string; onProgress?(done: number, total: number): void }
class DocumentOutputFontSamples {
  readonly fonts = new Map<string, Set<string>>()
  private characters = 0
  private readonly options: DocumentOutputFontOptions;
  constructor(options: DocumentOutputFontOptions) {
    this.options = options;
    }
  add(font: string, text: string): void {
    const sample = this.fonts.get(font) ?? new Set<string>()
    if (this.fonts.size >= 4096 && !this.fonts.has(font)) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '文档输出字体数量超过预算。')
    for (const character of text) if (!sample.has(character)) { sample.add(character); this.characters += character.length * 2 }
    if (sample.size > 65_536 || this.characters > this.options.maxWorkingBytes / 16) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '文档输出字体字符准备超过内存预算。')
    this.fonts.set(font, sample)
  }
}
/** Generated chart labels use their resolved font/text commands as evidence,
 * including combinations not explicitly present in any single style object. */
export async function prepareDocumentOutputFontSamples(samples: Iterable<{ font: string; text: string }>, options: DocumentOutputFontOptions): Promise<Document> {
  const fonts = new DocumentOutputFontSamples(options)
  for (const sample of samples) fonts.add(sample.font, sample.text)
  return loadDocumentOutputFonts(fonts.fonts, options)
}
/** Load every declared body/story/note font and its actual Unicode sample
 * before the shared layout computes line/page and anchor boundaries. */
export async function prepareDocumentOutputFonts(model: DocumentModel, options: DocumentOutputFontOptions): Promise<Document> {
  const check = () => assertDocumentWatermarkPreparation(options)
  check()
  const host = options.hostDocument ?? (typeof document !== 'undefined' ? document : undefined)
  if (!host?.fonts) throw new DocumentWatermarkPreparationError('EXPORT_FONT_PLATFORM_UNAVAILABLE', '文档输出需要浏览器字体与 Canvas 宿主。')
  const samples = new DocumentOutputFontSamples(options), seen = new Set<DocumentBlock>(), defaults = documentDefaultStyle(model).text
  let visited = 0
  const add = (run: DocumentBlock['runs'][number], text = run.text) => {
    for (const font of new Set([runFont(run), ...(run.eastAsiaFontFamily ? [runFont(run, 1, run.eastAsiaFontFamily)] : [])])) {
      samples.add(font, text)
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
  const blocksById = new Map([...seen].map(block => [block.id, block]))
  for (const control of model.contentControls ?? []) {
    const comb = control.textForm?.comb
    if (!comb?.placeholderSymbol) continue
    const block = blocksById.get(control.blockId), run = block?.runs[0] ?? { id: '', text: '', ...defaults }
    add({ ...run, ...(comb.placeholderFont ? { fontFamily: comb.placeholderFont } : {}) }, comb.placeholderSymbol)
  }
  add({ id: '', text: '汉字Aa😀', ...defaults })
  for (const section of Object.values(model.sectionHeaderFooters ?? {})) {
    for (const key of ['header', 'footer', 'firstPageHeader', 'firstPageFooter', 'evenPageHeader', 'evenPageFooter'] as const) {
      const content = section.storyContent?.[key]
      if (content?.runs) for (const run of content.runs) add(run)
      else add({ id: '', ...defaults, fontSize: 9, text: section[key] })
    }
    for (const field of section.pageFields ?? []) add({ id: '', ...defaults, fontSize: 9, ...field.textStyle, text: field.cachedResult ?? '1234567890' })
  }
  for (const kind of DOCUMENT_NOTE_KINDS) {
    const notes = documentNotesByKind(model, kind)
    for (const note of Object.values(notes ?? {})) for (const run of note.content?.runs ?? []) add(run)
    for (const key of ['separator', 'continuationSeparator', 'continuationNotice'] as const) for (const run of model.noteSettings?.[kind]?.[key]?.runs ?? []) add(run)
  }
  const shapeData = new Set<SheetShapeData>(), shapeText = (text: SheetShapeText) => {
    visit(sheetShapeTextBlocks(text))
    if (text.document) for (const owner of documentStoredBlockHosts(text.document)) visit(owner.blocks)
  }, collectShape = (data: SheetShapeData | undefined, depth = 0) => {
    if (!data || shapeData.has(data)) return
    if (depth > 64 || shapeData.size >= 250_000) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '文档输出绘图字体结构超过预算。')
    shapeData.add(data)
    if (data.text) shapeText(data.text)
    for (const node of Object.values(data.smartArt?.nodes ?? {})) shapeText(node.text)
    for (const child of Object.values(data.smartArt?.presentationShapes ?? {})) collectShape(child.data, depth + 1)
  }
  for (const shape of model.shapes ?? []) collectShape(shape.shapeData)
  let chartWork = 0
  for (const chart of model.charts ?? []) {
    check()
    const characters = new Set<string>('汉字Aa0123456789.-+%'), addText = (text: string) => {
      for (const character of text) characters.add(character)
      if (characters.size > 65_536 || characters.size * 2 > options.maxWorkingBytes / 16) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '文档图表字体字符超过预算。')
    }
    addText(chart.title ?? ''); addText(chart.subtitle ?? '')
    for (const field of chart.data.fields) addText(field)
    for (const row of chart.data.records) for (const value of row) {
      if (value !== null) addText(String(value))
      if (++chartWork % 8192 === 0) { await new Promise<void>(resolve => setTimeout(resolve, 0)); check() }
    }
    const text = [...characters].join(''), base = chart.options?.appearance?.font
    samples.add(chartFont(base), text)
    samples.add(chartFont(chartTitleFont(chart, 'title')), chart.title ?? '')
    samples.add(chartFont(chartTitleFont(chart, 'subtitle')), chart.subtitle ?? '')
    const stack: Array<{ value: unknown; depth: number }> = [{ value: chart.options, depth: 0 }, { value: chart.legend, depth: 0 }, { value: chart.xAxis, depth: 0 }, { value: chart.yAxis, depth: 0 }]
    while (stack.length) {
      const { value, depth } = stack.pop()!
      if (!value || typeof value !== 'object') continue
      if (depth > 64 || ++chartWork > 4_000_000) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '文档图表字体样式超过预算。')
      const font: ChartFontOptions = {}
      if ('family' in value && typeof value.family === 'string') font.family = value.family
      if ('fontSize' in value && typeof value.fontSize === 'number') font.fontSize = value.fontSize
      if ('bold' in value && typeof value.bold === 'boolean') font.bold = value.bold
      if ('italic' in value && typeof value.italic === 'boolean') font.italic = value.italic
      if (Object.keys(font).length) samples.add(chartFont({ ...base, ...font }), text)
      for (const child of Object.values(value)) if (child && typeof child === 'object') stack.push({ value: child, depth: depth + 1 })
    }
  }
  return loadDocumentOutputFonts(samples.fonts, options)
}

async function loadDocumentOutputFonts(fonts: ReadonlyMap<string, ReadonlySet<string>>, options: DocumentOutputFontOptions): Promise<Document> {
  const check = () => assertDocumentWatermarkPreparation(options), host = options.hostDocument ?? (typeof document !== 'undefined' ? document : undefined)
  check()
  if (!host?.fonts) throw new DocumentWatermarkPreparationError('EXPORT_FONT_PLATFORM_UNAVAILABLE', '文档输出需要浏览器字体与 Canvas 宿主。')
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
    check(); await wait(host.fonts.load(options.resolveFont?.(font) ?? font, [...sample].join('') || '汉字Aa')); check()
    options.onProgress?.(++done, fonts.size); await new Promise<void>(resolve => setTimeout(resolve, 0))
  }
  await wait(host.fonts.ready); check(); return host
}
