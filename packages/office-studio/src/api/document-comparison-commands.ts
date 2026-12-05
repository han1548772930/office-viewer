import { createOfficeParserClient, type ImportOptions, type OfficeParserClient } from '../services/wasmAdapter'
import { assertDocumentReviewUnlocked } from '../features/document/model/document-review-protection'
import { documentPendingRevisionCount, documentRevisionState } from '../features/document/model/document-revisions'
import { assertDocumentPermission } from '../features/document/permissions/document-permissions'
import { applyDocumentComparison, type DocumentComparisonMode, type DocumentComparisonOptions,
  type DocumentComparisonResult } from '../features/document/services/document-review-comparison'
import { assertDocumentSnapshotViewPermission } from './document-snapshot-permissions'
import type { DocumentReviewExecutionContext } from './document-revision-commands'
import type { OfficeStudio } from './office-studio'
import { assertDocumentComparisonFile, documentComparisonInputBudget, documentComparisonUrl, fetchDocumentComparisonFile } from '../platform/dom/document-comparison-source'

export const DOCUMENT_COMPARISON_COMMANDS = { compare: 'doc.command.compare-document', combine: 'doc.command.combine-document' } as const
export interface DocumentComparisonInput extends DocumentReviewExecutionContext, DocumentComparisonOptions { expectedUserId?: string }
export interface DocumentComparisonFileOptions extends DocumentComparisonOptions {
  signal?: AbortSignal
  onProgress?: ImportOptions['onProgress']
  expectedRevision?: number
}
export type { DocumentComparisonMode, DocumentComparisonOptions, DocumentComparisonResult } from '../features/document/services/document-review-comparison'
export type { DocumentComparisonGranularity } from '../features/document/services/document-review-diff'
export type DocumentComparisonSource = File | string | Readonly<{ kind: 'storage' }>
export interface DocumentComparisonStorageRequest {
  mode: DocumentComparisonMode
  unitId: string
  userId: string
  signal: AbortSignal
}
export type DocumentComparisonStorageProvider = (request: DocumentComparisonStorageRequest) => File | null | Promise<File | null>

interface ComparisonStorageBindings {
  bindings: Array<{ load: DocumentComparisonStorageProvider }>
  revision: number
  pending: Set<AbortController>
}
const storageProviders = new WeakMap<OfficeStudio, ComparisonStorageBindings>()

const stalePicker = () => new Error('宿主存储选择器已更改，请重新选择修订稿。')
function invalidateStorageBindings(state: ComparisonStorageBindings): void {
  state.revision++
  const pending = [...state.pending]; state.pending.clear()
  for (const request of pending) request.abort(stalePicker())
}
const sources = new WeakMap<object, { source: File | URL | 'storage'; signal?: AbortSignal; onProgress?: ImportOptions['onProgress'] }>()

/** Optional host picker for the same active instance. Disposal restores the
 * prior picker; requests from a replaced picker never reach the parser. */
export function bindDocumentComparisonStorageProvider(api: OfficeStudio, load: DocumentComparisonStorageProvider): { dispose(): void } {
  const instance = api.authority
  if (instance.isDisposed || typeof load !== 'function') throw new TypeError('修订稿存储选择器无效。')
  let selected = storageProviders.get(instance)
  if (!selected) { selected = { bindings: [], revision: 0, pending: new Set() }; storageProviders.set(instance, selected) }
  const state = selected, registration = { load }
  state.bindings.push(registration); invalidateStorageBindings(state)
  return { dispose() {
    const index = state.bindings.indexOf(registration)
    if (index < 0) return
    const active = index === state.bindings.length - 1
    state.bindings.splice(index, 1)
    if (active) invalidateStorageBindings(state)
    if (!state.bindings.length && storageProviders.get(instance) === state) storageProviders.delete(instance)
  } }
}

export function hasDocumentComparisonStorageProvider(api: OfficeStudio): boolean {
  const instance = api.authority
  return !instance.isDisposed && !!storageProviders.get(instance)?.bindings.length
}

/** Observers see comparison options; file handles, URLs and task callbacks
 * remain local to the originating command request. */
export function withDocumentComparisonSource<T extends DocumentComparisonInput>(input: T, source: DocumentComparisonSource,
  runtime: Pick<DocumentComparisonFileOptions, 'signal' | 'onProgress'> = {}): T {
  if (typeof source === 'string') sources.set(input, { ...runtime, source: documentComparisonUrl(source) })
  else if (source && 'kind' in source && source.kind === 'storage') sources.set(input, { ...runtime, source: 'storage' })
  else {
    assertDocumentComparisonFile(source as File)
    sources.set(input, { ...runtime, source: source as File })
  }
  return input
}

export function withDocumentComparisonFile<T extends DocumentComparisonInput>(input: T, file: File,
  runtime: Pick<DocumentComparisonFileOptions, 'signal' | 'onProgress'> = {}): T {
  return withDocumentComparisonSource(input, file, runtime)
}

async function readStorage(provider: DocumentComparisonStorageProvider, request: DocumentComparisonStorageRequest, current: () => void): Promise<File | null> {
  request.signal.throwIfAborted()
  return new Promise((resolve, reject) => {
    const cancel = () => reject(request.signal.reason)
    request.signal.addEventListener('abort', cancel, { once: true })
    Promise.resolve().then(() => { current(); return provider(request) })
      .then(resolve, reject).finally(() => request.signal.removeEventListener('abort', cancel))
  })
}

/** ONLYOFFICE web-apps f79972a (ReviewChanges.onCompareClick/onCombineClick
 * and openDocumentFromStorage): a selected file, URL or host storage item
 * supplies a second document without replacing the current working unit. */
export function registerDocumentComparisonCommands(api: OfficeStudio, parserFactory: () => OfficeParserClient = createOfficeParserClient): void {
  const tasks = new Map<string, AbortController>()
  const register = (mode: DocumentComparisonMode) => api.registerCommand<DocumentComparisonInput, DocumentComparisonResult | false>(DOCUMENT_COMPARISON_COMMANDS[mode], async raw => {
    const payload = sources.get(raw)
    sources.delete(raw)
    if (!payload) throw new TypeError('文档比较命令缺少修订稿。')
    const { unitId, expectedRevision, expectedUserId, expectedHistoryGeneration, granularity, reviewer, acceptExistingChanges } = raw
    const model = api.getDocumentModel(unitId), revision = api.getDocumentRevision(unitId), userId = api.currentUserId
    const history = api.editor.history.units[unitId], savepoint = api.editor.history.captureSavepoint(unitId)
    const activeId = api.activeDocumentId, activeKind = api.editor.state.activeKind, navigation = api.workbenchNavigationGeneration
    const inputGeneration = api.documentInput.get(unitId)?.generation
    const permission = { documentId: unitId, userId }
    const controller = new AbortController(), abort = () => controller.abort(payload.signal?.reason)
    const storage = payload.source === 'storage' ? storageProviders.get(api.authority) : undefined
    const picker = storage?.bindings.at(-1), pickerRevision = storage?.revision
    const assertCurrent = () => {
      if (payload.signal?.aborted) abort()
      controller.signal.throwIfAborted()
      if (picker && (storageProviders.get(api.authority) !== storage || storage?.revision !== pickerRevision)) {
        throw stalePicker()
      }
      if (!model || api.isDisposed || api.getDocumentModel(unitId) !== model || api.getDocumentRevision(unitId) !== revision
        || api.currentUserId !== userId || api.activeDocumentId !== activeId || api.editor.state.activeKind !== activeKind
        || api.workbenchNavigationGeneration !== navigation
        || api.editor.history.units[unitId] !== history || api.documentInput.get(unitId)?.generation !== inputGeneration
        || expectedRevision !== undefined && expectedRevision !== revision || expectedUserId !== undefined && expectedUserId !== userId
        || expectedHistoryGeneration !== undefined && expectedHistoryGeneration !== savepoint.generation) throw new Error('文档、用户或编辑会话已改变，请重新选择文件。')
      const live = api.editor.history.captureSavepoint(unitId)
      if (live.generation !== savepoint.generation || live.revision !== savepoint.revision) throw new Error('文档历史已改变，请重新选择文件。')
      api.assertContentReadAllowed(unitId); api.assertContentEditAllowed(unitId)
      assertDocumentPermission(model.permissionRules ?? [], permission, 'view')
      assertDocumentPermission(model.permissionRules ?? [], permission, 'edit')
      assertDocumentReviewUnlocked(model)
    }
    assertCurrent()
    assertDocumentSnapshotViewPermission(model!, userId)
    if (mode === 'compare' && documentPendingRevisionCount(documentRevisionState(model!)) && acceptExistingChanges !== true) {
      throw new Error('比较前需要确认接受原稿中已有的修订。')
    }
    const source = payload.source
    if (source === 'storage' && !picker) throw new Error('当前工作台没有提供修订稿存储选择器。')
    let parser: OfficeParserClient | undefined
    tasks.get(unitId)?.abort(); tasks.set(unitId, controller)
    storage?.pending.add(controller)
    const timeout = setTimeout(() => controller.abort(new Error('读取修订稿超时。')), 120_000)
    payload.signal?.addEventListener('abort', abort, { once: true })
    try {
      assertCurrent()
      let file: File | null
      if (source === 'storage') {
        file = await readStorage(picker!.load, { mode, unitId, userId, signal: controller.signal }, assertCurrent)
      } else if (source instanceof URL) {
        payload.onProgress?.({ stage: 'reading', message: '正在下载修订稿…' })
        file = await fetchDocumentComparisonFile(source, controller.signal, assertCurrent)
      } else file = source
      assertCurrent()
      if (file === null) return false
      assertDocumentComparisonFile(file)
      parser = parserFactory()
      const parsed = await parser.parse(file, { unitId, baseRevision: revision, signal: controller.signal,
        budget: { maxInputBytes: documentComparisonInputBudget }, onProgress: payload.onProgress, isCurrent: () => { assertCurrent(); return true } })
      assertCurrent()
      if (parsed.kind !== 'document' || parsed.format !== 'docx') throw new TypeError('所选文件不是 DOCX 文档。')
      assertDocumentSnapshotViewPermission(parsed.model, userId)
      let result = { changed: false, insertions: 0, deletions: 0, acceptedExisting: 0 }
      const changed = api.commitDocument(unitId, mode === 'compare' ? '比较文档修订' : '合并文档修订', draft => {
        result = applyDocumentComparison(draft, parsed.model, mode, { granularity, reviewer, acceptExistingChanges }, permission)
      })
      return { ...result, changed }
    } finally {
      clearTimeout(timeout)
      storage?.pending.delete(controller)
      payload.signal?.removeEventListener('abort', abort)
      if (tasks.get(unitId) === controller) tasks.delete(unitId)
      parser?.dispose()
    }
  }, { asynchronous: true })
  const commands = [register('compare'), register('combine')]
  const closed = api.events.addEvent('DocDisposed', ({ unitId }) => { tasks.get(unitId)?.abort(); tasks.delete(unitId) })
  const disposed = api.events.addEvent('LifeCycleChanged', ({ stage }) => {
    if (stage !== 'disposed') return
    for (const task of tasks.values()) task.abort()
    tasks.clear(); storageProviders.delete(api.authority); for (const command of commands) command.dispose(); closed.dispose(); disposed.dispose()
  })
}
