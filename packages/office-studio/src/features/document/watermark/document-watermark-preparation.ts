import type { SheetWatermarkUser } from '../../../domain/sheet-watermark'

export class DocumentWatermarkPreparationError extends Error {
  readonly code: string;
  constructor(code: string, message: string) { super(message);
    this.code = code;
     this.name = 'DocumentWatermarkPreparationError' }
}
import type { DocumentTextWorkerFactories } from '../layout/document-text-preparation'

export interface DocumentWatermarkPreparationOptions extends DocumentTextWorkerFactories {
  signal?: AbortSignal; deadline: number; isCurrent?: () => boolean; maxWorkingBytes: number; user?: SheetWatermarkUser
}
export function assertDocumentWatermarkPreparation(options: DocumentWatermarkPreparationOptions): void {
  if (options.signal?.aborted) throw new DocumentWatermarkPreparationError('CANCELLED', '文档水印准备已取消。')
  if (options.isCurrent?.() === false) throw new DocumentWatermarkPreparationError('EXPORT_STALE_RESULT', '文档已变化，旧水印准备结果已丢弃。')
  if (performance.now() >= options.deadline) throw new DocumentWatermarkPreparationError('EXPORT_TIMEOUT', '文档水印准备超时。')
  if (!Number.isSafeInteger(options.maxWorkingBytes) || options.maxWorkingBytes < 1024 * 1024) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '文档水印准备的工作内存预算无效。')
}
