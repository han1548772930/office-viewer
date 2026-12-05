import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import { createOfficeParserClient, type ImportOptions, type OfficeParserClient } from '../services/wasmAdapter.ts'
import { canNativeWorkbookStructure } from '../features/sheet-protection/workbook-native-capabilities.ts'
import { canViewWorksheetProtection } from '../features/sheet-protection/range-protection.ts'
import { applyExternalWorkbookLinkChange, captureExternalWorkbookCache, externalWorkbookRefreshUnchanged, resolvedExternalWorkbookSlots, validateExternalRefreshSources,
  type ExternalWorkbookLinkChange, type ExternalWorkbookLinkSource } from '../features/sheet-workbench/sheet-external-link-service.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { WORKBOOK_EXTERNAL_CACHE_CELLS, WORKBOOK_EXTERNAL_LINK_LIMIT, type WorkbookExternalLink } from '../domain/sheet-external-links.ts'
import { forgetWorkbookExternalLinkStartup, openExternalLinkEditor, releaseExternalLinkEditors } from './sheet-external-link-editors.ts'

export const WORKBOOK_EXTERNAL_LINK_COMMANDS = { open: 'sheet.operation.open-external-workbook-links', change: 'sheet.command.external-workbook-links' } as const
export type ExternalWorkbookLinkCommandInput = ExternalWorkbookLinkChange & { unitId: string; expectedRevision?: number }
export interface ExternalWorkbookLinkRuntime { file?: File; files?: readonly File[]; signal?: AbortSignal }
export interface WorkbookExternalLinkSourceRequest { unitId: string; userId: string; slot: number; target: string; signal: AbortSignal }
/** Instance-owned integrations may return a permitted File. No stored link is fetched by Office Studio. */
export type WorkbookExternalLinkSourceResolver = (request: WorkbookExternalLinkSourceRequest) => File | undefined | Promise<File | undefined>
function resolveSource(resolver: WorkbookExternalLinkSourceResolver, request: WorkbookExternalLinkSourceRequest): Promise<File | undefined> {
  const { signal } = request
  signal.throwIfAborted()
  return new Promise((resolve, reject) => {
    const abort = () => { signal.removeEventListener('abort', abort); reject(signal.reason) }
    signal.addEventListener('abort', abort, { once: true })
    // A host promise may ignore cancellation. Detach the command immediately,
    // and still observe a late rejection without accepting a stale file.
    Promise.resolve().then(() => { signal.throwIfAborted(); return resolver(request) }).then(value => {
      signal.removeEventListener('abort', abort)
      if (signal.aborted) reject(signal.reason); else resolve(value)
    }, error => { signal.removeEventListener('abort', abort); reject(error) })
  })
}
const owners = new WeakMap<object, ExternalWorkbookLinkRuntime>()
const taskUnits = new WeakMap<OfficeStudio, Set<Map<AbortController, string>>>()
export function workbookExternalLinkTaskRunning(api: OfficeStudio, unitId: string): boolean {
  for (const tasks of taskUnits.get(api.authority ?? api) ?? []) for (const owner of tasks.values()) if (owner === unitId) return true
  return false
}
/** The source handle is local to a command owner, never sent to observers or history. */
export function bindExternalWorkbookLinkRuntime<T extends object>(input: T, runtime: ExternalWorkbookLinkRuntime): T {
  owners.set(input, runtime)
  return input
}
export async function parseExternalWorkbookFile(file: File, options: ImportOptions, parserFactory: () => OfficeParserClient = createOfficeParserClient) {
  if (!(file instanceof File) || !file.size || !/\.(?:xlsx|xlsm|xlsb|xls|ods|xml)$/i.test(file.name)) throw new TypeError('请选择有效的本地工作簿文件。')
  const parser = parserFactory()
  try {
    const result = await parser.parse(file, options)
    if (result.kind !== 'workbook' || result.format === 'xml' && !result.capabilities.includes('spreadsheetMl2003')) throw new TypeError('外部链接的源文件必须是工作簿。')
    return result.model
  } finally { parser.dispose() }
}
/** Each explicitly authorized file is parsed serially in its own Worker. No workbook is committed unless all caches are ready. */
export async function parseExternalWorkbookBatch(sources: readonly ExternalWorkbookLinkSource[], files: readonly File[], userId: string,
  options: ImportOptions, current: () => void, parserFactory?: () => OfficeParserClient): Promise<Map<number, WorkbookExternalLink>> {
  const batch = new Map<number, WorkbookExternalLink>(), byName = new Map(files.map(file => [file.name, file]))
  if (byName.size !== files.length || files.length !== sources.length || new Set(sources.map(item => item.sourceName)).size !== sources.length) {
    throw new Error('每个链接必须明确对应一个本地源文件。')
  }
  let cells = 0, textUnits = 0
  for (const { sourceName, slot } of sources) {
    current()
    const file = byName.get(sourceName)
    if (!file) throw new Error(`未选择链接 [${slot}] 对应的本地文件。`)
    const model = await parseExternalWorkbookFile(file, options, parserFactory)
    const cache = await captureExternalWorkbookCache(model, userId, current)
    for (const sheet of cache.sheets) for (const cell of sheet.cells) {
      cells++; textUnits += cell.value?.length ?? 0
    }
    if (cells > WORKBOOK_EXTERNAL_CACHE_CELLS || textUnits > 64 * 1024 * 1024) throw new RangeError('全部链接的缓存超出容量。')
    batch.set(slot, cache)
  }
  current()
  return batch
}

function commandInput(input: unknown): ExternalWorkbookLinkCommandInput {
  if (!input || typeof input !== 'object' || Array.isArray(input)) throw new TypeError('外部链接参数无效。')
  const value = input as ExternalWorkbookLinkCommandInput
  if (typeof value.unitId !== 'string' || !value.unitId.trim() || value.expectedRevision !== undefined && (!Number.isSafeInteger(value.expectedRevision) || value.expectedRevision < 0)) throw new TypeError('外部链接工作簿身份无效。')
  const id = { unitId: value.unitId, expectedRevision: value.expectedRevision }
  if (value.kind === 'break' || value.kind === 'refreshResolved' && value.slots !== undefined) {
    if (!Array.isArray(value.slots) || !value.slots.length || value.slots.length > WORKBOOK_EXTERNAL_LINK_LIMIT || value.slots.some(slot => !Number.isSafeInteger(slot) || slot < 1)) throw new TypeError('无效的链接编号。')
    return { ...id, kind: value.kind, slots: [...new Set(value.slots)] }
  }
  if (value.kind === 'refreshResolved') return { ...id, kind: value.kind }
  if (value.kind === 'refreshAll') {
    if (!Array.isArray(value.sources) || !value.sources.length || value.sources.length > WORKBOOK_EXTERNAL_LINK_LIMIT) throw new TypeError('无效的链接源列表。')
    const sources = value.sources.map(entry => {
      if (!entry || !Number.isSafeInteger(entry.slot) || entry.slot < 1 || typeof entry.sourceName !== 'string' || !entry.sourceName.trim() || entry.sourceName.length > 512) {
        throw new TypeError('无效的链接源文件。')
      }
      return { slot: entry.slot, sourceName: entry.sourceName }
    })
    return { ...id, kind: value.kind, sources }
  }
  if (value.kind === 'updateMode') {
    if (!['userSet', 'always', 'never'].includes(value.mode)) throw new TypeError('无效的链接更新方式。')
    return { ...id, kind: value.kind, mode: value.mode }
  }
  if (value.kind === 'attach' || value.kind === 'refresh' || value.kind === 'changeSource') {
    if (typeof value.sourceName !== 'string' || !value.sourceName.trim() || value.sourceName.length > 512
      || value.newTarget !== undefined && (typeof value.newTarget !== 'string' || value.newTarget.length > 8192)
      || value.kind !== 'attach' && (!Number.isSafeInteger(value.slot) || value.slot < 1)) throw new TypeError('外部链接的源工作簿无效。')
    const source = { ...id, sourceName: value.sourceName, newTarget: value.newTarget }
    return value.kind === 'attach' ? { ...source, kind: value.kind } : { ...source, kind: value.kind, slot: value.slot }
  }
  throw new TypeError('外部链接操作无效。')
}

export function registerWorkbookExternalLinkCommands(api: OfficeStudio, parserFactory: () => OfficeParserClient = () => api.createParserClient()): Disposable {
  const tasks = new Map<AbortController, string>()
  const authority = api.authority ?? api, instanceTasks = taskUnits.get(authority) ?? new Set<Map<AbortController, string>>()
  instanceTasks.add(tasks); taskUnits.set(authority, instanceTasks)
  const disposedWorkbook = api.events?.addEvent('WorkbookDisposed', ({ workbookId }) => {
    forgetWorkbookExternalLinkStartup(api, workbookId)
    for (const [task, unitId] of tasks) if (unitId === workbookId) task.abort()
  })
  const registeredOpen = api.registerCommand<{ unitId: string }, boolean>(WORKBOOK_EXTERNAL_LINK_COMMANDS.open, input => {
    if (!input || typeof input.unitId !== 'string' || !api.getWorkbookModel(input.unitId) || api.isDisposed) return false
    api.assertContentReadAllowed(input.unitId)
    return openExternalLinkEditor(api, input.unitId)
  })
  const registered = api.registerCommand<ExternalWorkbookLinkCommandInput, boolean>(WORKBOOK_EXTERNAL_LINK_COMMANDS.change, async raw => {
    const input = commandInput(raw), runtime = owners.get(raw), requested = workbookCommandParamsSignature(input), guard = workbookCommandGuard(raw)
    const { unitId } = input, model = api.getWorkbookModel(unitId), revision = api.getWorkbookRevision(unitId), userId = api.currentUserId
    const generation = api.editor.history.captureSavepoint(unitId).generation, permissionGeneration = api.getWorkbookProtectionPermissionGeneration(unitId)
    const controller = new AbortController(), cancel = () => controller.abort(runtime?.signal?.reason)
    const resolve = input.kind === 'refreshResolved' ? api.workbookExternalLinkSourceResolver : undefined
    const current = () => {
      if (runtime?.signal?.aborted) cancel()
      controller.signal.throwIfAborted(); guard?.()
      if (!model || api.isDisposed || api.isReadOnly || api.currentUserId !== userId || api.getWorkbookRevision(unitId) !== revision
        || input.expectedRevision !== undefined && input.expectedRevision !== revision || api.getWorkbookModel(unitId) !== model
        || api.editor.history.captureSavepoint(unitId).generation !== generation || api.getWorkbookProtectionPermissionGeneration(unitId) !== permissionGeneration
        || input.kind === 'refreshResolved' && api.workbookExternalLinkSourceResolver !== resolve
        || workbookCommandParamsSignature(commandInput(raw)) !== requested) throw new Error('工作簿、权限或链接请求已改变。')
      api.assertContentReadAllowed(unitId)
      if (!canNativeWorkbookStructure(model) || !model.sheets.some(sheet => canViewWorksheetProtection(sheet, userId))) throw new Error('当前工作簿不允许管理外部链接。')
    }
    current(); tasks.set(controller, unitId)
    runtime?.signal?.addEventListener('abort', cancel, { once: true })
    try {
      let cache: WorkbookExternalLink | undefined, batch: Map<number, WorkbookExternalLink> | undefined
      if (input.kind === 'refreshResolved') {
        if (!resolve) throw new Error('没有配置受信任的工作簿链接源，请选择本地文件。')
        batch = new Map()
        let cells = 0, textUnits = 0
        for (const { slot, target } of resolvedExternalWorkbookSlots(model!.externalLinks?.links ?? [], input.slots)) {
          current()
          const file = await resolveSource(resolve, { unitId, userId, slot, target, signal: controller.signal })
          current()
          if (!file) throw new Error(`没有为链接 [${slot}] 提供受信任的源文件；仍使用已有缓存。`)
          const source = await parseExternalWorkbookFile(file, { signal: controller.signal, unitId, baseRevision: revision,
            isCurrent: () => { current(); return true } }, parserFactory)
          const receipt = await captureExternalWorkbookCache(source, userId, current)
          for (const sheet of receipt.sheets) for (const cell of sheet.cells) { cells++; textUnits += cell.value?.length ?? 0 }
          if (cells > WORKBOOK_EXTERNAL_CACHE_CELLS || textUnits > 64 * 1024 * 1024) throw new RangeError('全部链接的缓存超出容量。')
          batch.set(slot, receipt)
        }
      } else if (input.kind === 'refreshAll') {
        validateExternalRefreshSources(model!.externalLinks?.links ?? [], input.sources)
        batch = await parseExternalWorkbookBatch(input.sources, runtime?.files ?? [], userId, {
          signal: controller.signal, unitId, baseRevision: revision, isCurrent: () => { current(); return true },
        }, current, parserFactory)
      } else if ('sourceName' in input) {
        if (!runtime?.file || runtime.file.name !== input.sourceName) throw new Error('请明确选择源工作簿。')
        const source = await parseExternalWorkbookFile(runtime.file, { signal: controller.signal, unitId, baseRevision: revision,
          isCurrent: () => { current(); return true } }, parserFactory)
        cache = await captureExternalWorkbookCache(source, userId, current)
      }
      current()
      // An unchanged periodic receipt must not clone/recalculate the workbook,
      // create undo entries or mark a saved document dirty.
      const unchanged = externalWorkbookRefreshUnchanged(model!, input, cache, batch)
      current()
      if (unchanged) return false
      return await api.commitWorkbookAsync(unitId, '工作簿外部链接', draft => applyExternalWorkbookLinkChange(draft, input, userId, cache, batch), {
        recalculate: input.kind !== 'updateMode', expectedRevision: revision, expectedHistoryGeneration: generation,
        assertCurrent: current, signal: controller.signal,
      })
    } finally { tasks.delete(controller); runtime?.signal?.removeEventListener('abort', cancel) }
  }, { asynchronous: true })
  return { dispose: () => {
    registeredOpen.dispose(); registered.dispose(); disposedWorkbook?.dispose()
    for (const task of tasks.keys()) task.abort()
    tasks.clear(); instanceTasks.delete(tasks)
    if (!instanceTasks.size) taskUnits.delete(authority)
    releaseExternalLinkEditors(api)
  } }
}
