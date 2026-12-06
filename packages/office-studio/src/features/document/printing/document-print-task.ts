import type { SheetWatermarkModel, SheetWatermarkUser } from '../../../domain/sheet-watermark'
import type { DocumentPermissionContext } from '../permissions/document-permissions'
import type { ChartThemeRegistry } from '../../charts/chart-theme-registry'
import { assertDocumentWatermarkJson } from '../watermark/document-watermark-model'
import type { DocumentTextWorkerFactories } from '../layout/document-text-preparation'

export const DOCUMENT_PRINT_COMMAND = 'doc.command.print'

export interface DocumentPrintSettings {
  scope: 'all' | 'pages' | 'current'; startPage: number; endPage: number; currentPage: number
  copies: number; reverse: boolean; color: 'color' | 'grayscale'; dpr: number
}
export interface DocumentPrintOptions extends DocumentTextWorkerFactories {
  signal?: AbortSignal; deadline?: number; isCurrent?: () => boolean; maxWorkingBytes?: number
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
export function normalizeDocumentPrintSettings(value: unknown = {}): DocumentPrintSettings {
  assertDocumentWatermarkJson(value)
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.keys(value).some(key => !['scope', 'startPage', 'endPage', 'currentPage', 'copies', 'reverse', 'color', 'dpr'].includes(key))) throw new DocumentPrintError('DOC_PRINT_INVALID_SETTINGS', '文档打印设置字段无效。')
  const settings: DocumentPrintSettings = { scope: 'all', startPage: 1, endPage: 1, currentPage: 1, copies: 1, reverse: false, color: 'color', dpr: 2, ...value }
  if (!['all', 'pages', 'current'].includes(settings.scope) || !['color', 'grayscale'].includes(settings.color) || typeof settings.reverse !== 'boolean'
    || ['startPage', 'endPage', 'currentPage'].some(key => { const value = settings[key as 'startPage' | 'endPage' | 'currentPage']; return !Number.isSafeInteger(value) || value < 1 || value > 40_000 })
    || settings.endPage < settings.startPage || !Number.isSafeInteger(settings.copies) || settings.copies < 1 || settings.copies > 999
    || ![1, 2, 3, 4].includes(settings.dpr)) throw new DocumentPrintError('DOC_PRINT_INVALID_SETTINGS', '文档打印页码、份数或质量设置无效。')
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
