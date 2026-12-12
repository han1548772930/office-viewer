import type { DocumentDrawingRef } from '../../../domain/document-shapes'
import type { SheetWatermarkModel, SheetWatermarkUser } from '../../../domain/sheet-watermark'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import type { DocumentSelection } from '../model/document-model'
import type { DocumentPermissionContext } from '../permissions/document-permissions'
import type { ChartThemeRegistry } from '../../charts/chart-theme-registry'
import { assertDocumentWatermarkJson } from '../watermark/document-watermark-model'
import type { DocumentTextWorkerFactories } from '../layout/document-text-preparation'
import { DOCUMENT_PHYSICAL_FRAME_LIMIT } from '../layout/document-frame-replay'

export const DOCUMENT_PRINT_COMMAND = 'doc.command.print'
export const DOCUMENT_PRINT_RANGE_MAX_LENGTH = DOCUMENT_PHYSICAL_FRAME_LIMIT * 12

export interface DocumentPrintSettings {
  scope: 'all' | 'pages' | 'current' | 'custom' | 'selection'; startPage: number; endPage: number; currentPage: number
  pageRanges?: string
  copies: number; reverse: boolean; color: 'color' | 'grayscale'; dpr: number
}
export interface DocumentPrintOptions extends DocumentTextWorkerFactories {
  signal?: AbortSignal; deadline?: number; isCurrent?: () => boolean; maxWorkingBytes?: number
  /** Required only for selection output. Source coordinates belong to this model snapshot. */
  selection?: DocumentSelection
  /** Disjoint full list paragraphs in document order, exclusive with a single range or drawings. */
  listSelectionRanges?: readonly DocumentSelection[]
  /** Mutually exclusive with selection. Use top-level drawing references. */
  drawingSelection?: readonly DocumentDrawingRef[]
  /** Captured physical occurrences of repeated canvas objects. Omitted for logical selections. */
  drawingInstances?: ReadonlyMap<string, { page: number; key?: string }>
  selectionHost?: DocumentAuxiliaryBlockHost
  permission?: DocumentPermissionContext; user?: SheetWatermarkUser; instanceWatermark?: SheetWatermarkModel | null
  hostDocument?: Document; settings?: Partial<DocumentPrintSettings>; chartThemes?: ChartThemeRegistry
  onProgress?(stage: 'fonts' | 'layout' | 'media' | 'render', completed: number, total: number): void
  beforePrint?(): void
}
export class DocumentPrintError extends Error {
  readonly code: string;
  constructor(code: string, message: string) { super(message);
    this.code = code;
     this.name = 'DocumentPrintError' }
}

// Physical page numbers are independent of logical PAGE field resets.
export function documentPrintPageRanges(value: unknown, pageCount = DOCUMENT_PHYSICAL_FRAME_LIMIT): Array<{ start: number; end: number }> {
  const invalid = () => new DocumentPrintError('DOC_PRINT_INVALID_RANGE', '请输入有效的物理页码范围，如 1,3-5,8-。')
  if (typeof value !== 'string' || !value || value.length > DOCUMENT_PRINT_RANGE_MAX_LENGTH) throw invalid()
  const entries = value.split(/[,，]/u, DOCUMENT_PHYSICAL_FRAME_LIMIT + 1)
  if (entries.length > DOCUMENT_PHYSICAL_FRAME_LIMIT) throw invalid()
  return entries.map(entry => {
    const match = /^(\d*)(?:\s*(-)\s*(\d*))?$/u.exec(entry.trim())
    if (!match || (!match[1] && !match[3])) throw invalid()
    const start = match[1] ? Number(match[1]) : 1
    const end = match[3] ? Number(match[3]) : match[2] ? pageCount : start
    if (![start, end].every(page => Number.isSafeInteger(page) && page > 0 && page <= DOCUMENT_PHYSICAL_FRAME_LIMIT)) throw invalid()
    if (start > pageCount || end > pageCount) throw new DocumentPrintError('DOC_PRINT_PAGE_RANGE', '打印页码超出当前文档的物理页数。')
    return { start: Math.min(start, end), end: Math.max(start, end) }
  })
}

export function normalizeDocumentPrintSettings(value: unknown = {}, pageCount?: number): DocumentPrintSettings {
  assertDocumentWatermarkJson(value)
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.keys(value).some(key => !['scope', 'startPage', 'endPage', 'currentPage', 'pageRanges', 'copies', 'reverse', 'color', 'dpr'].includes(key))) throw new DocumentPrintError('DOC_PRINT_INVALID_SETTINGS', '文档打印设置字段无效。')
  const settings: DocumentPrintSettings = { scope: 'all', startPage: 1, endPage: 1, currentPage: 1, copies: 1, reverse: false, color: 'color', dpr: 2, ...value }
  if (!['all', 'pages', 'current', 'custom', 'selection'].includes(settings.scope) || !['color', 'grayscale'].includes(settings.color) || typeof settings.reverse !== 'boolean'
    || [settings.startPage, settings.endPage, settings.currentPage].some(page => !Number.isSafeInteger(page) || page < 1 || page > DOCUMENT_PHYSICAL_FRAME_LIMIT)
    || settings.endPage < settings.startPage || !Number.isSafeInteger(settings.copies) || settings.copies < 1 || settings.copies > 999
    || ![1, 2, 3, 4].includes(settings.dpr)) throw new DocumentPrintError('DOC_PRINT_INVALID_SETTINGS', '文档打印页码、份数或质量设置无效。')
  if (settings.scope === 'custom') documentPrintPageRanges(settings.pageRanges, pageCount)
  else if (settings.pageRanges !== undefined) throw new DocumentPrintError('DOC_PRINT_INVALID_RANGE', '自定义页码仅用于自定义打印范围。')
  return settings
}
export function assertDocumentPrintTask(options: DocumentPrintOptions): void {
  if (options.signal?.aborted) throw new DocumentPrintError('CANCELLED', '文档打印已取消。')
  if (options.isCurrent?.() === false) throw new DocumentPrintError('DOC_PRINT_STALE', '文档或用户上下文已变化，旧打印任务已丢弃。')
  if (options.deadline !== undefined && performance.now() >= options.deadline) throw new DocumentPrintError('DOC_PRINT_TIMEOUT', '文档打印准备超时。')
  const maximum = options.maxWorkingBytes ?? 256 * 1024 * 1024
  if (!Number.isSafeInteger(maximum) || maximum < 1024 * 1024) throw new DocumentPrintError('DOC_PRINT_MEMORY_LIMIT', '文档打印工作内存预算无效。')
}
export async function yieldDocumentPrint(options: DocumentPrintOptions): Promise<void> {
  assertDocumentPrintTask(options); await new Promise<void>(resolve => globalThis.setTimeout(resolve, 0)); assertDocumentPrintTask(options)
}
/** Promise waits release listeners/timers on abort, deadline, stale state and
 * either settlement. Underlying decode/fetch receives the owning job signal. */
export async function waitForDocumentPrint<T>(promise: Promise<T>, options: DocumentPrintOptions): Promise<T> {
  assertDocumentPrintTask(options)
  return new Promise<T>((resolve, reject) => {
    let settled = false
    const release = () => { clearInterval(poll); options.signal?.removeEventListener('abort', abort) }
    const finish = (error: unknown, value?: T) => { if (settled) return; settled = true; release(); error === undefined ? resolve(value as T) : reject(error) }
    const verify = () => { try { assertDocumentPrintTask(options) } catch (error) { finish(error) } }
    const abort = () => finish(new DocumentPrintError('CANCELLED', '文档打印已取消。'))
    const poll = setInterval(verify, 50)
    options.signal?.addEventListener('abort', abort, { once: true })
    promise.then(value => { try { assertDocumentPrintTask(options); finish(undefined, value) } catch (error) { finish(error) } }, error => finish(error))
    verify()
  })
}
