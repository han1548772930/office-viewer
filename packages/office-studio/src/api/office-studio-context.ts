import { OfficeKinds } from '../domain/office-kind.ts'
import { createPinia, disposePinia } from 'pinia'
import { shallowReactive, shallowRef, watch } from 'vue'
import { WorkbenchUiBindings } from '../platform/ribbon/workbench-operations.ts'
import { CommandAvailability } from '../platform/commands/command-availability.ts'
import type { OfficeKind, DocumentModel, WorkbookModel } from '../domain/model'
import { cloneModel } from '../domain/serialization'
import { equivalentModelData } from '../platform/commands/model-equivalence'
import { applyExcelWorkbookView, toExcelWorkbookView } from '../services/excelViewAdapter'
import { bindContentHistoryAuthority } from '../stores/historyStore'
import { useScopedEditorStore } from '../stores/editorStore'
import { useSheetFormatPainterStore } from '../features/sheet-workbench/sheet-format-painter-store.ts'
import { useSheetSelectionStore } from '../features/sheet-workbench/sheet-selection-store'
import { canViewWorksheetProtection } from '../features/sheet-protection/range-protection'
import { copyWorkbookFormulaClock } from '../features/formula/workbook-formula-clock'
import type { OfficeStudio } from './office-studio'
import type { OfficeCommandHandler } from './office-studio'
import { SHEET_HYPERLINK_OPERATIONS } from '../features/sheet-workbench/sheet-hyperlink.ts'
import { SHEET_SLICER_INSERT_DIALOG } from './sheet-slicer-ui-commands.ts'
import { SHEET_SPARKLINE_OPEN_PANEL, SHEET_SPARKLINE_OPEN_SELECTOR } from './sheet-sparkline-ui-commands.ts'

/** A context supplies UI defaults to command handlers. Model publication,
 * history callbacks and every compute service remain owned by OfficeStudio. */
const authorityMethods = new Set([
  'getWorkbookModel', 'getDocumentModel', 'getWorkbookRevision', 'getDocumentRevision', 'getWorkbookIds', 'getDocumentIds',
  'getWorkbook', 'getDocument', 'hasDocument', 'getDocumentFieldCacheAdapter',
  'commitWorkbook', 'commitWorkbookCandidate', 'prepareWorkbookChange', 'prepareWorkbookCandidate', 'commitChartChange', 'commitPivotChange',
  'commitDocument', 'commitDocumentTransaction', 'commitDocumentPermissionRules',
  'replaceWorkbookModel', 'replaceWorkbookHistorySnapshot', 'replaceDocumentModel', 'replaceDocumentHistorySnapshot',
  'applyWorkbookOperation', 'applySynchronizedContent', 'prepareSynchronizedWorkbookHistory', 'getSynchronizedContent',
  'advanceWorkbookRevision', 'advanceDocumentRevision', 'queueContentPublication',
  'scheduleWorkbookFormulas', 'initializeWorkbookFormulas', 'captureWorkbookFormulaContext', 'workbookFormulaContextCurrent',
  'publishWorkbookFormulaCaches', 'publishWorkbookFormulaDependencyTrees', 'cacheWorkbookFormulaGraph', 'readWorkbookFormulaGraph',
  'waitForWorkbookFormulas', 'registerFormulaFunction', 'registerAsyncFormulaFunction', 'getFormulaCustomFunctions',
  'setInitialFormulaComputing', 'setFormulaReturnDependencyTree', 'executeFormulaCalculation', 'stopFormulaCalculation',
  'registerContentWriteGuard', 'registerContentReadGuard', 'assertContentReadAllowed', 'notifyContentReadPermissionChanged', 'registerOutputPermissionGuard', 'bindAuthenticatedServerIdentity',
  'disposeUnit', 'createWorkbenchContext',
  'provideService', 'getService', 'registerPlugin', 'unregisterPlugin', 'getInstalledPlugins',
])
// These commands are installed and released with the view. Falling back to
// another window would dispatch an operation against its selection.
const viewCommands = new Set<string>([...Object.values(SHEET_HYPERLINK_OPERATIONS),
  SHEET_SLICER_INSERT_DIALOG, SHEET_SPARKLINE_OPEN_PANEL, SHEET_SPARKLINE_OPEN_SELECTOR])
class ContextCommands extends Map<string, OfficeCommandHandler<never, unknown>> {
  fallback?: ReadonlyMap<string, OfficeCommandHandler<never, unknown>>
  override get(id: string) { return super.get(id) ?? (viewCommands.has(id) ? undefined : this.fallback?.get(id)) }
  override has(id: string) { return super.has(id) || !viewCommands.has(id) && this.fallback?.has(id) === true }
  owns(id: string) { return super.has(id) }
}
class ContextAsyncCommands extends Set<string> {
  fallback?: ReadonlySet<string>
  override has(id: string) { return super.has(id) || !viewCommands.has(id) && this.fallback?.has(id) === true }
}
export interface OfficeStudioContextHooks {
  initialize(context: OfficeStudio): void
  settled(context: OfficeStudio): void
  release(context: OfficeStudio): void
}
export interface OfficeStudioContextOptions {
  readOnly?: boolean | (() => boolean)
  workbookWindow?: { activeSheetId?: string }
}
const scopedWrites = new Set([
  'commitWorkbook', 'commitWorkbookCandidate', 'commitWorkbookCandidates', 'commitWorkbookCandidatesAsync', 'commitWorkbookWithValidation', 'commitChartChange', 'commitPivotChange',
  'commitDocument', 'commitDocumentTransaction', 'commitDocumentPermissionRules',
  'replaceWorkbookModel', 'replaceWorkbookHistorySnapshot', 'replaceDocumentModel', 'replaceDocumentHistorySnapshot',
  'applySynchronizedContent', 'prepareSynchronizedWorkbookHistory', 'disposeUnit', 'createWorkbook', 'createWorkbookAsync', 'createDocument', 'createDocumentAsync',
])

/** The scoped facade has no constructor, model copies or second formula engine.
 * The Proxy only selects the receiver of existing command and platform code. */
export function createOfficeStudioContext(owner: OfficeStudio, kind: OfficeKind, unitId: string,
  hooks: OfficeStudioContextHooks, options: OfficeStudioContextOptions = {}): OfficeStudio {
  const pinia = createPinia()
  let closed = false, projecting = false
  const workbookWindow = kind === OfficeKinds.Workbook ? options.workbookWindow : undefined
  const windowSheetId = shallowRef(workbookWindow?.activeSheetId)
  let windowModel: { source: WorkbookModel; sheetId: string; projected: WorkbookModel } | undefined
  const readOnly = () => typeof options.readOnly === 'function' ? options.readOnly() : options.readOnly === true
  const assertWrite = () => {
    if (closed || owner.isDisposed) throw new Error('子工作台已关闭。')
    if (readOnly()) throw new Error('当前嵌入工作台只读。')
  }
  const releaseHistory = bindContentHistoryAuthority(pinia, owner.editor.history, assertWrite, readOnly)
  const editor = useScopedEditorStore(pinia)
  const commands = new ContextCommands(), asynchronousCommands = new ContextAsyncCommands()
  const releases: Array<() => void> = []
  const commandAvailabilityRevision = shallowRef(0)
  const commandAvailability = new CommandAvailability(() => { commandAvailabilityRevision.value++ })
  const local = new Map<PropertyKey, unknown>([
    ['editor', editor], ['workbenchPinia', pinia], ['sheetFormatPainter', useSheetFormatPainterStore(pinia)], ['commands', commands], ['asynchronousCommands', asynchronousCommands],
    ['commandAvailability', commandAvailability], ['commandAvailabilityRevision', commandAvailabilityRevision],
    ['workbenchUiOwners', new WorkbenchUiBindings()], ['stopModelSync', releases], ['recentDocumentPastes', new Map()],
    ['pendingDocumentInputPublications', new Set<string>()], ['pendingSheetSelection', undefined], ['publishedSheetSelection', undefined],
    ['_activeWorkbookId', kind === OfficeKinds.Workbook ? unitId : owner.activeWorkbookId],
    ['_activeDocumentId', kind === OfficeKinds.Document ? unitId : owner.activeDocumentId],
    ['_workbenchNavigationGeneration', 0], ['documentInputCommandDepth', 0], ['workbookSelectionPublicationDepth', 0], ['selectionPublication', 0],
  ])
  if (workbookWindow) {
    local.set('sheetSelections', useSheetSelectionStore(pinia))
    local.set('worksheetZoom', shallowReactive(new Map()))
    local.set('worksheetZoomToFit', shallowReactive(new Map()))
    local.set('worksheetZoomGuards', new Map())
    local.set('workbookWindowSelection', (id: string, sheetId: string) => {
      if (id !== unitId) return false
      windowSheetId.value = sheetId
      project()
      return true
    })
    local.set('getWorkbookModel', (id: string) => {
      if (closed) return undefined
      const source = owner.getWorkbookModel(id)
      if (!source || id !== unitId) return source
      const canView = (sheet: WorkbookModel['sheets'][number]) => sheet.visible !== false && canViewWorksheetProtection(sheet, owner.currentUserId)
      const selected = windowSheetId.value ?? source.activeSheetId
      const sheetId = source.sheets.find(sheet => sheet.id === selected && canView(sheet))?.id ?? source.sheets.find(canView)?.id ?? source.activeSheetId
      if (!windowModel || windowModel.source !== source || windowModel.sheetId !== sheetId) {
        windowModel = { source, sheetId, projected: copyWorkbookFormulaClock(source, { ...source, activeSheetId: sheetId }) }
      }
      return windowModel.projected
    })
  }
  const bound = new Map<PropertyKey, unknown>()
  const context = new Proxy(owner, {
    get(target, key, receiver) {
      if (key === 'authority') return owner
      if (key === 'isReadOnly') return readOnly()
      if (key === 'disposed' || key === 'isDisposed') return closed || owner.isDisposed
      if (key === 'dispose') return close
      if (local.has(key)) return local.get(key)
      if (bound.has(key)) return bound.get(key)
      const value: unknown = Reflect.get(target, key, receiver)
      if (typeof value !== 'function') return value
      // Workbook windows route navigation through their own selection projection.
      // Content publication below still binds to the shared authority.
      const authoritative = typeof key === 'string' && authorityMethods.has(key)
        && !(key === 'applyWorkbookOperation' && workbookWindow)
      const invoke = value.bind(authoritative ? target : receiver)
      const method = typeof key === 'string' && scopedWrites.has(key) ? (...args: unknown[]) => { assertWrite(); return invoke(...args) }
        : key === 'executeCommandSync' || key === 'executeCommand' ? (id: string, ...args: unknown[]) => {
          if (readOnly() && !commands.owns(id)) assertWrite()
          return invoke(id, ...args)
        } : invoke
      bound.set(key, method)
      return method
    },
    set(target, key, value) {
      if (local.has(key)) { local.set(key, value); return true }
      return Reflect.set(target, key, value, target)
    },
  })
  function project(): void {
    if (closed || owner.isDisposed || projecting) return
    projecting = true
    try {
      const workbook = context.getWorkbookModel(context.activeWorkbookId)
      const document = owner.getDocumentModel(context.activeDocumentId)
      if (workbook && editor.workbook.model !== workbook) editor.workbook.replace(workbook)
      if (document && editor.document.model !== document) editor.document.replace(document)
    } finally { projecting = false }
  }
  function close(): void {
    if (closed) return
    closed = true
    hooks.release(context)
    for (const release of releases.splice(0)) release()
    commands.clear(); asynchronousCommands.clear()
    windowModel = undefined
    releaseHistory()
    disposePinia(pinia)
  }
  function replaceDocument(model: DocumentModel): boolean {
    const id = context.activeDocumentId, before = owner.getDocumentModel(id)
    if (!before || model.id !== id) throw new Error('子工作台文档已更换。')
    const after = cloneModel(model)
    if (equivalentModelData(before, after, ['modified'])) return false
    return context.commitDocument(id, '编辑文档', draft => replaceSnapshot(draft, after))
  }
  editor.replaceDocumentFromView = replaceDocument
  editor.replaceWorkbookFromView = (view, locale) => {
    const id = context.activeWorkbookId, before = context.getWorkbookModel(id)
    if (!before || view.id !== id) throw new Error('子工作台工作簿已更换。')
    if (equivalentModelData(toExcelWorkbookView(before), view, ['id', 'activeSheetId'])) {
      if (view.activeSheetId && view.activeSheetId !== before.activeSheetId) context.setSelection(id, view.activeSheetId,
        { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 })
      return false
    }
    const after = applyExcelWorkbookView(before, view, locale)
    if (workbookWindow) after.activeSheetId = owner.getWorkbookModel(id)!.activeSheetId
    return context.commitWorkbook(id, '编辑工作簿', draft => replaceSnapshot(draft, after))
  }
  project()
  editor.setActiveKind(kind)
  editor.history.activate(unitId)
  try {
    hooks.initialize(context)
    // Builtins were registered for the context's UI defaults; plugin commands
    // added later are resolved from the authority's command registry.
    commands.fallback = Reflect.get(owner, 'commands')
    asynchronousCommands.fallback = Reflect.get(owner, 'asynchronousCommands')
    releases.push(
      watch(() => [editor.state.activeKind, editor.workbook.model.id, editor.workbook.model.activeSheetId,
        editor.document.model.id, context.currentUserId], () => {
        local.set('_workbenchNavigationGeneration', context.workbenchNavigationGeneration + 1)
      }, { flush: 'sync' }),
      owner.editor.history.onSettled(project, error => owner.reportObserverError('ContentChanged', error)),
      watch(() => owner.editor.history.isApplying, applying => {
        if (applying || closed) return
        hooks.settled(context)
      }, { flush: 'sync' }),
    )
    if (workbookWindow) releases.push(watch(() => owner.currentUserId, project, { flush: 'sync' }))
    for (const name of ['ContentChanged', 'WorkbookDisposed', 'DocDisposed', 'LifeCycleChanged'] as const) {
      const subscription = owner.events.addEvent(name, event => {
        if (name === 'LifeCycleChanged' && 'stage' in event && event.stage === 'disposed') close()
        else if (name === 'WorkbookDisposed' && 'workbookId' in event && event.workbookId === context.activeWorkbookId
          || name === 'DocDisposed' && 'unitId' in event && event.unitId === context.activeDocumentId) close()
        else project()
      })
      releases.push(() => subscription.dispose())
    }
    return context
  } catch (error) { close(); throw error }
}
function replaceSnapshot<T extends WorkbookModel | DocumentModel>(draft: T, snapshot: T): void {
  for (const key of Object.keys(draft)) if (!Object.hasOwn(snapshot, key)) Reflect.deleteProperty(draft, key)
  Object.assign(draft, snapshot)
}
