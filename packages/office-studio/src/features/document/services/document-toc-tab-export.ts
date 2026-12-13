import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import type { DocumentLayout, LayoutLine } from '../layout/document-layout-types'
import { createTextMeasurer } from '../layout/document-layout'
import { prepareDocumentTextLayout, type DocumentTextWorkerFactories } from '../layout/document-text-preparation'
import { DOCUMENT_PAGINATION_MAX_BYTES } from '../layout/document-pagination-protocol'
import { DocumentFontRegistry } from '../fonts/document-font-registry'
import { prepareDocumentOutputFonts } from './document-output-fonts'
import { runText } from '../model/document-model'
import { documentTocBlocks, type DocumentTocMetadata } from '../toc/document-toc'
import { documentTextFields } from '../model/document-text-fields'
import { documentTocPageResultField } from '../toc/document-toc-instructions'

export interface DocumentTocExportTab {
  offset: number
  positionPx: number
  alignment: 'left' | 'center' | 'right' | 'decimal'
  leader: 'none' | 'dots' | 'dashes' | 'underline' | 'heavy' | 'middleDots'
}
export interface DocumentTocTabExportEntry {
  paragraphId: string
  tocId: string
  runs: DocumentBlock['runs']
  style: DocumentBlock['style']
  stops: DocumentTocExportTab[]
}
export interface DocumentTocTabExportModel extends DocumentModel {
  /** Writer-only measurements of the detached export candidate. */
  officeDocumentTocTabMetrics?: {
    version: 1
    source: { kind: 'canvas2d'; id: string }
    entries: DocumentTocTabExportEntry[]
  }
}
export interface DocumentTocTabExportOptions extends DocumentTextWorkerFactories {
  requestId: string
  documentId?: string
  modelRevision?: number
  maxWorkingBytes: number
  deadline: number
  signal?: AbortSignal
  isCurrent?(): boolean
  hostDocument?: Document
}
export class DocumentTocTabExportError extends Error {
  readonly code: string
  constructor(code: string, message: string) { super(message); this.code = code; this.name = 'DocumentTocTabExportError' }
}

function check(options: DocumentTocTabExportOptions): void {
  if (options.signal?.aborted) throw new DocumentTocTabExportError('CANCELLED', '目录制表位准备已取消。')
  if (options.isCurrent?.() === false) throw new DocumentTocTabExportError('EXPORT_STALE_RESULT', '文档已变化，目录制表位准备结果已丢弃。')
  if (performance.now() >= options.deadline) throw new DocumentTocTabExportError('EXPORT_TIMEOUT', '目录制表位准备超时。')
}

/** The paragraph frame survives physical page, cell and drawing-wrap translations. */
function paragraphOrigin(line: LayoutLine): number {
  if (!Number.isFinite(line.paragraphOriginXOffset))
    throw new DocumentTocTabExportError('COMPUTE_TASK_FAILED', '目录制表位缺少实际段落坐标。')
  return line.x + line.paragraphOriginXOffset!
}

/** Capture actual UTF-16 tabs and their laid-out destinations, not estimates
 * from a page number or a fixed paper width. Caller retains the layout owner. */
export function documentTocTabExportEntries(model: DocumentModel, layout: DocumentLayout, maximumBytes: number,
  checkCurrent: () => void = () => {}): DocumentTocTabExportEntry[] {
  if (layout.inspectionHost) throw new DocumentTocTabExportError('COMPUTE_TASK_FAILED', '辅助内容检查页不能代替目录的物理分页。')
  const linesByBlock = new Map<string, LayoutLine[]>()
  for (const line of layout.lines) {
    if (line.host || line.repeatedHeader) continue
    const id = line.target.cellBlockId ?? line.target.blockId, lines = linesByBlock.get(id) ?? []
    lines.push(line); linesByBlock.set(id, lines)
  }
  const entries: DocumentTocTabExportEntry[] = []
  let sourceBytes = 0, totalStops = 0
  for (const block of documentTocBlocks(model)) {
    checkCurrent()
    const metadata = block.metadata.documentToc as DocumentTocMetadata, text = runText(block.runs)
    if (metadata.role !== 'entry' || !text.includes('\t')) continue
    const lines = linesByBlock.get(block.id) ?? [], pages = documentTextFields(block).filter(documentTocPageResultField)
    const stops: DocumentTocExportTab[] = [], offsets = new Set<number>()
    for (const line of lines) {
      const origin = paragraphOrigin(line)
      for (const glyph of line.glyphs) {
        if (glyph.text !== '\t' || offsets.has(glyph.offset)) continue
        if (text[glyph.offset] !== '\t') throw new DocumentTocTabExportError('COMPUTE_TASK_FAILED', '目录制表位没有对应到当前正文。')
        if (!glyph.tab) throw new DocumentTocTabExportError('COMPUTE_TASK_FAILED', '目录制表位尚未获得可核实的停站。')
        const page = pages.find(field => field.startOffset === glyph.end && (!field.endBlockId || field.endBlockId === block.id))
        const digits = page && glyph.tab ? line.glyphs.filter(item => item.offset >= page.startOffset && item.end <= page.endOffset) : []
        const positionPx = glyph.tab.positionPx ?? (page && digits.length ? Math.max(...digits.map(item => item.x + item.width)) : glyph.x + glyph.width) - origin
        if (!Number.isFinite(positionPx) || positionPx < 0 || positionPx * 15 > 2_147_483_647)
          throw new DocumentTocTabExportError('COMPUTE_TASK_FAILED', '目录制表位的原生位置超出容量。')
        offsets.add(glyph.offset)
        stops.push({ offset: glyph.offset, positionPx, alignment: glyph.tab.alignment ?? (page ? 'right' : 'left'), leader: glyph.tab.leader })
      }
    }
    const tabOffsets = [...text.matchAll(/\t/g)].map(match => match.index)
    if (tabOffsets.some(offset => !offsets.has(offset))) throw new DocumentTocTabExportError('COMPUTE_TASK_FAILED', '目录制表位尚未获得完整的实际布局。')
    if (stops.length > 16_384 || (totalStops += stops.length) > 1_000_000 || entries.length >= 100_000)
      throw new DocumentTocTabExportError('WASM_MEMORY_LIMIT', '目录制表位超过原生写出容量。')
    const entry = { paragraphId: block.id, tocId: metadata.id, runs: cloneModel(block.runs), style: cloneModel(block.style), stops }
    sourceBytes += JSON.stringify(entry).length * 2
    if (!Number.isSafeInteger(maximumBytes) || maximumBytes <= 0 || sourceBytes > maximumBytes / 4)
      throw new DocumentTocTabExportError('WASM_MEMORY_LIMIT', '目录制表位来源超过导出工作内存预算。')
    entries.push(entry)
  }
  return entries
}

/** Use the same fonts, shaping and Worker pagination as the document Canvas.
 * The detached model, live history and retained native source stay separate. */
export async function prepareDocumentTocTabExport(model: DocumentModel, options: DocumentTocTabExportOptions): Promise<DocumentTocTabExportModel> {
  check(options)
  const { officeDocumentTocTabMetrics: _old, ...author } = model as DocumentTocTabExportModel
  if (!documentTocBlocks(author).some(block => (block.metadata.documentToc as DocumentTocMetadata).role === 'entry' && runText(block.runs).includes('\t'))) return author
  const host = options.hostDocument ?? (typeof document === 'undefined' ? undefined : document)
  if (!host) throw new DocumentTocTabExportError('EXPORT_FONT_PLATFORM_UNAVAILABLE', '目录制表位导出需要字体度量宿主。')
  if (!Number.isSafeInteger(options.maxWorkingBytes) || options.maxWorkingBytes < 1024 || !options.requestId.trim())
    throw new DocumentTocTabExportError('EXPORT_INVALID_INPUT', '目录制表位导出上下文无效。')
  const registry = new DocumentFontRegistry(host)
  let measurer: ReturnType<typeof createTextMeasurer> | undefined
  try {
    const fonts = await registry.prepare(author, { signal: options.signal, deadline: options.deadline, isCurrent: options.isCurrent, maximumBytes: options.maxWorkingBytes })
    await prepareDocumentOutputFonts(author, { ...options, hostDocument: host, resolveFont: fonts.resolveFont })
    check(options)
    measurer = createTextMeasurer(host, true)
    const layout = await prepareDocumentTextLayout(author, measurer, { ...options, fonts,
      documentId: options.documentId ?? author.id ?? options.requestId, modelRevision: options.modelRevision ?? 0,
      maximumPaginationBytes: Math.min(DOCUMENT_PAGINATION_MAX_BYTES, Math.floor(options.maxWorkingBytes / 2)) })
    check(options)
    const entries = documentTocTabExportEntries(author, layout, options.maxWorkingBytes, () => check(options))
    await new Promise<void>(resolve => setTimeout(resolve, 0)); check(options)
    return { ...author, officeDocumentTocTabMetrics: { version: 1, source: { kind: 'canvas2d', id: options.requestId }, entries } }
  } finally { measurer?.dispose?.(); registry.dispose() }
}
