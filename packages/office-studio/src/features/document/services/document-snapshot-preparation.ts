import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentInput } from '../../../api/model-utils'
import { cloneModel } from '../../../domain/serialization'
import type { DocumentSnapshotRequest } from '../../../parser/document-snapshot-contracts'
import { isInternalDocumentSnapshot } from '../../../parser/document-snapshot-contracts'
import { ParserError, serializeParserError } from '../../../parser/errors'
import { upgradeDocumentLegacyStoryBlocks } from '../../../parser/documentNormalizer'
import type { ParseProgress } from '../../../parser/contracts'
import { createWasmTaskControl, isWasmErrorData, isWasmRecord, isWasmTaskMetrics, matchesWasmTaskControl } from '../../../platform/wasm/task-protocol'
import type { WasmTaskBudget, WasmTaskControl, WasmTaskMetrics } from '../../../platform/wasm/task-protocol'
import { documentEffectiveSectionSetup } from './document-settings'
import { documentSectionIds } from './section-header-footer'

export interface DocumentSnapshotPreparationOptions {
  workerFactory?: () => Worker
  /** Independent previews must not replace the live document-opening worker. */
  owner?: object
  signal?: AbortSignal
  current?: () => boolean
  timeoutMs?: number
  budget?: Partial<WasmTaskBudget>
  onProgress?: (progress: ParseProgress) => void
}
export class DocumentSnapshotPreparationRequiredError extends Error {
  readonly code = 'DOCUMENT_SNAPSHOT_PREPARATION_REQUIRED'
  constructor() { super('旧文档快照需要原生分节来源归一化，请使用 createDocumentAsync 或 createOfficeStudioAsync 打开。') }
}
const record = (value: unknown): Record<string, unknown> => isWasmRecord(value) ? value : {}
/** Only inspect typed flags and field presence here. XML is parsed in Rust. */
export function documentSnapshotNeedsNativePreparation(input: DocumentInput): boolean {
  const value = record(input)
  if (value.kind !== 'document' || !Array.isArray(value.blocks) || value.body !== undefined || value.documentStyle !== undefined) return false
  const source = record(record(value.metadata).source), sections = source.sectionLayout
  if (!Array.isArray(sections)) return false
  const markers = value.blocks.map(record).filter(block => block.type === DocBlockType.SectionBreak)
  return sections.some((section, index) => {
    const flags = record(record(section).geometry).unsupportedFeatures
    if (flags !== undefined && !Array.isArray(flags)) throw new TypeError('原生分节来源标志须为数组。')
    const setup = record(index === 0 ? value.sectionSetup : record(markers[index - 1]?.sectionBreak).setup)
    return Array.isArray(flags) && flags.some(flag => flag === 'explicitSectionColumnWidths' || flag === 'implicitSectionColumnGap')
      && !setup.columnProperties && !setup.columnSource
  })
}

export interface PreparedDocumentSnapshot {
  model: DocumentModel
  migratedSections: number
  task: { context: WasmTaskControl; metrics: WasmTaskMetrics }
}
interface Pending {
  context: WasmTaskControl; bytes: number; started: number; options: DocumentSnapshotPreparationOptions
  resolve(value: PreparedDocumentSnapshot): void; reject(error: Error): void; release(): void
}
interface SnapshotScope { worker?: Worker; pending?: Pending; readingController?: AbortController }
const defaultScope: SnapshotScope = {}
const ownerScopes = new WeakMap<object, SnapshotScope>()
function scopeFor(options: DocumentSnapshotPreparationOptions): SnapshotScope {
  if (!options.owner) return defaultScope
  let scope = ownerScopes.get(options.owner)
  if (!scope) { scope = {}; ownerScopes.set(options.owner, scope) }
  return scope
}
function deadline(options: DocumentSnapshotPreparationOptions): number {
  const value = options.timeoutMs ?? 120_000
  if (!Number.isFinite(value) || value <= 0 || value > 2_147_483_647) throw new RangeError('文档快照归一化超时设置无效。')
  return value
}
function failure(value: unknown): ParserError { const data = serializeParserError(value); return new ParserError(data.code, data.message) }
function stop(error: Error, scope: SnapshotScope, task = scope.pending): void {
  if (!task || scope.pending !== task) return
  scope.pending = undefined; scope.worker?.terminate(); scope.worker = undefined; task.release(); task.reject(error)
}
export function releaseDocumentSnapshotPreparationOwner(owner: object): void {
  const scope = ownerScopes.get(owner)
  if (!scope) return
  scope.readingController?.abort(); scope.readingController = undefined
  stop(new DOMException('文档快照预览宿主已释放。', 'AbortError'), scope)
  ownerScopes.delete(owner)
}
async function normalizeBytes(bytes: ArrayBuffer, unitId: string, options: DocumentSnapshotPreparationOptions): Promise<PreparedDocumentSnapshot> {
  if (options.signal?.aborted) throw new DOMException('文档快照归一化已取消。', 'AbortError')
  if (options.current && !options.current()) throw new ParserError('PARSE_STALE_RESULT', '文档快照打开上下文已失效。')
  const timeoutMs = deadline(options)
  const context = createWasmTaskControl('parse', crypto.randomUUID(), unitId, 0, options.budget)
  if (!bytes.byteLength || bytes.byteLength > context.budget.maxInputBytes || bytes.byteLength > context.budget.maxWorkingBytes) throw new ParserError('WASM_MEMORY_LIMIT', '文档快照超过归一化预算。')
  const scope = scopeFor(options)
  if (scope.pending) stop(new ParserError('SUPERSEDED', '已被新的文档快照打开任务替代。'), scope)
  return new Promise((resolve, reject) => {
    const abort = () => stop(new DOMException('文档快照归一化已取消。', 'AbortError'), scope, task)
    const timeout = setTimeout(() => stop(new ParserError('PARSE_TIMEOUT', '文档快照归一化超时。'), scope, task), timeoutMs)
    const task: Pending = { context, bytes: bytes.byteLength, started: performance.now(), options, resolve, reject,
      release: () => { clearTimeout(timeout); options.signal?.removeEventListener('abort', abort) } }
    scope.pending = task; options.signal?.addEventListener('abort', abort, { once: true })
    if (options.signal?.aborted) { abort(); return }
    try {
      const instance = options.workerFactory?.() ?? new Worker(new URL('../../../parser/document-snapshot.worker.ts', import.meta.url), { type: 'module', name: 'office-document-snapshot' })
      scope.worker = instance
      instance.onerror = event => stop(new ParserError('WORKER_FAILED', '文档快照任务异常：' + event.message), scope, task)
      instance.onmessageerror = () => stop(new ParserError('WORKER_MESSAGE_FAILED', '文档快照结果无法传输。'), scope, task)
      instance.onmessage = ({ data }: MessageEvent<unknown>) => {
        if (scope.pending !== task) return
        try {
          if (!isWasmRecord(data)) throw new ParserError('WASM_PROTOCOL_MISMATCH', '快照 Worker 消息无效。')
          if (data.type === 'protocol-error') { if (!isWasmErrorData(data.error)) throw new ParserError('WASM_PROTOCOL_MISMATCH', '快照错误无效。'); stop(failure(data.error), scope, task); return }
          if (!matchesWasmTaskControl(data.context, context)) throw new ParserError('WASM_PROTOCOL_MISMATCH', '快照任务身份或版本不匹配。')
          if (task.options.signal?.aborted || task.options.current && !task.options.current()) { stop(new ParserError('PARSE_STALE_RESULT', '文档快照打开上下文已失效。'), scope, task); return }
          if (data.type === 'error') { if (!isWasmErrorData(data.error)) throw new ParserError('WASM_PROTOCOL_MISMATCH', '快照错误无效。'); stop(failure(data.error), scope, task); return }
          if (data.type === 'progress') {
            if (!isWasmRecord(data.progress) || typeof data.progress.message !== 'string' || !['loading', 'normalizing'].includes(String(data.progress.stage))) throw new ParserError('WASM_PROTOCOL_MISMATCH', '快照进度无效。')
            options.onProgress?.({ stage: data.progress.stage === 'loading' ? 'loading' : 'normalizing', message: data.progress.message }); return
          }
          if (data.type !== 'success' || !isInternalDocumentSnapshot(data.snapshot) || data.snapshot.id !== context.unitId
            || !Number.isSafeInteger(data.migratedSections) || Number(data.migratedSections) < 0 || !isWasmTaskMetrics(data.metrics)
            || data.metrics.boundary.inputBytes !== task.bytes || data.metrics.boundary.inputCopies !== 1 || data.metrics.boundary.jsonConversions !== 1
            || data.metrics.boundary.outputCopies !== 0 || data.metrics.boundary.outputBytes !== 0
            || data.metrics.transport.inputTransfers !== 1 || data.metrics.transport.inputBytes !== task.bytes || data.metrics.transport.outputTransfers !== 0
            || data.metrics.transport.outputBytes !== 0 || data.metrics.transport.structuredResultMessages !== 1) throw new ParserError('WASM_PROTOCOL_MISMATCH', '快照结果或复制计量无效。')
          for (const sectionId of documentSectionIds(data.snapshot)) documentEffectiveSectionSetup(data.snapshot, sectionId)
          scope.pending = undefined; instance.terminate(); scope.worker = undefined; task.release()
          resolve({ model: upgradeDocumentLegacyStoryBlocks(data.snapshot), migratedSections: Number(data.migratedSections), task: { context, metrics: { ...data.metrics, totalMs: performance.now() - task.started } } })
        } catch (error) { stop(failure(error), scope, task) }
      }
      const request: DocumentSnapshotRequest = { type: 'normalize-document-snapshot', context, bytes,
        moduleUrl: new URL(import.meta.env.BASE_URL + 'wasm/office_parser.js', window.location.href).href }
      instance.postMessage(request, [bytes])
    } catch (error) { stop(failure(error), scope, task) }
  })
}

export async function prepareDocumentSnapshotInput(input: DocumentInput, options: DocumentSnapshotPreparationOptions = {}): Promise<DocumentInput> {
  if (options.signal?.aborted) throw new DOMException('文档快照打开已取消。', 'AbortError')
  if (options.current && !options.current()) throw new ParserError('PARSE_STALE_RESULT', '文档快照打开上下文已失效。')
  if (!documentSnapshotNeedsNativePreparation(input)) return cloneModel(input)
  scopeFor(options).readingController?.abort()
  // Encoding synchronously captures detached source bytes before yielding;
  // the caller's model is never handed to the Worker as a mutable owner.
  const bytes = new TextEncoder().encode(JSON.stringify(input)), unitId = typeof input.id === 'string' && input.id.trim() ? input.id : crypto.randomUUID()
  return { ...(await normalizeBytes(bytes.buffer, unitId, options)).model }
}
export async function openDocumentSnapshotFile(file: File, options: DocumentSnapshotPreparationOptions = {}): Promise<PreparedDocumentSnapshot> {
  if (options.signal?.aborted) throw new DOMException('文档快照读取已取消。', 'AbortError')
  const admission = createWasmTaskControl('parse', crypto.randomUUID(), 'snapshot-admission', 0, options.budget)
  if (!Number.isSafeInteger(file.size) || file.size <= 0 || file.size > admission.budget.maxInputBytes || file.size > admission.budget.maxWorkingBytes) throw new ParserError('WASM_MEMORY_LIMIT', '文档快照文件超过归一化预算。')
  const timeoutMs = deadline(options), started = performance.now(), controller = new AbortController()
  const scope = scopeFor(options)
  scope.readingController?.abort(); scope.readingController = controller
  if (scope.pending) stop(new ParserError('SUPERSEDED', '已被新的文档快照文件替代。'), scope)
  const cancel = () => controller.abort()
  options.signal?.addEventListener('abort', cancel, { once: true })
  try {
    const bytes = await new Promise<ArrayBuffer>((resolve, reject) => {
      const abort = () => { cleanup(); reject(new DOMException('文档快照读取已取消。', 'AbortError')) }
      const timer = setTimeout(() => { cleanup(); reject(new ParserError('PARSE_TIMEOUT', '文档快照读取超时。')); controller.abort() }, timeoutMs)
      const cleanup = () => { clearTimeout(timer); controller.signal.removeEventListener('abort', abort) }
      controller.signal.addEventListener('abort', abort, { once: true })
      if (options.signal?.aborted || controller.signal.aborted) { abort(); return }
      void Promise.resolve().then(() => file.arrayBuffer()).then(value => { cleanup(); resolve(value) }, error => { cleanup(); reject(error) })
    })
    if (scope.readingController === controller) scope.readingController = undefined
    if (bytes.byteLength !== file.size) throw new ParserError('FILE_READ_FAILED', '快照文件长度与声明大小不一致。')
    const remaining = timeoutMs - (performance.now() - started)
    if (remaining <= 0) throw new ParserError('PARSE_TIMEOUT', '文档快照打开超时。')
    const result = await normalizeBytes(bytes, 'snapshot-' + crypto.randomUUID(), { ...options, signal: controller.signal, timeoutMs: remaining })
    return { ...result, task: { ...result.task, metrics: { ...result.task.metrics, totalMs: performance.now() - started } } }
  } finally {
    options.signal?.removeEventListener('abort', cancel)
    if (scope.readingController === controller) scope.readingController = undefined
  }
}
