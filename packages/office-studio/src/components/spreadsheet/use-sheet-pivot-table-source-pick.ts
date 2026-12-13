import { isVisibleSheetGrid } from '../../features/sheet-workbench/sheet-worksheet-visibility.ts'
import { computed, onScopeDispose, ref, shallowRef, triggerRef, watch } from 'vue'
import type { SheetPivotTableSidebarContext } from './use-sheet-pivot-table-ui.ts'
import type { SheetPivotTableRangePreview } from './use-sheet-pivot-chart-ui.ts'
import type { SheetFormulaReferenceCanvasState } from '../../features/sheet-workbench/sheet-formula-reference-pick.ts'
import type { GridRange } from '../../rendering/spreadsheet/layout.ts'
import { canViewWorksheetProtection } from '../../features/sheet-protection/range-protection.ts'
import { prepareSheetPivotTablePanelSource } from '../../features/pivot/services/sheet-pivot-table-ui.ts'
import { qualifiedPivotPick, canPickSheetPivotTableRange, sheetPivotTablePickedReference, sheetPivotTableRangeGuide,
  sheetPivotTableReferenceSheet } from '../../features/pivot/services/sheet-pivot-table-range-pick.ts'

export interface SheetPivotTableSourcePickTarget { unitId: string; sheetId: string; userId: string; assertCurrent(): void }
export interface SheetPivotTableSourcePickRequest {
  id: number
  reference: string
  sheetId: string
  context: SheetPivotTableSidebarContext
  current(): boolean
}
interface SourcePickSession extends SheetPivotTableSourcePickRequest {
  epoch: number
  preview?: SheetPivotTableRangePreview
  resolve(reference: string | undefined): void
}
interface SourcePickOptions {
  context(): SheetPivotTableSidebarContext | undefined
  active(): boolean
  preview(target: SheetPivotTableSourcePickTarget, lifecycle: { stop(): void; cancel(): void; busy(): boolean; restore(): void }): SheetPivotTableRangePreview | undefined
}

/** The range guide owns a temporary viewport; authoritative selection stays on the report. */
export function useSheetPivotTableSourcePick(options: SourcePickOptions) {
  const request = shallowRef<SourcePickSession>(), error = ref(''), composing = ref(false)
  let sequence = 0, disposed = false, releasing = false
  function reportError(session: SourcePickSession, reason: unknown): void {
    if (request.value === session || !request.value && sequence === session.id) {
      error.value = reason instanceof Error ? reason.message : String(reason)
    }
  }
  function finish(value?: string, expected?: SourcePickSession): boolean {
    const session = request.value
    if (!session || expected && session !== expected || releasing) return false
    releasing = true
    try {
      const valid = session.current()
      let accepted = false
      try {
        session.preview?.close()
        accepted = valid && session.current() && session.context.current()
      } catch (reason) { reportError(session, reason) }
      finally { composing.value = false; request.value = undefined; session.resolve(accepted ? value : undefined) }
      return accepted
    } finally { releasing = false }
  }
  function display(sheetId: string): boolean {
    const session = request.value
    if (!session || composing.value || !session.current() || !session.preview) return false
    const sheet = session.context.studio.getWorkbookModel(session.context.unitId)?.sheets
      .find(item => item.id === sheetId && isVisibleSheetGrid(item))
    if (!sheet || !canViewWorksheetProtection(sheet, session.context.studio.currentUserId)) return false
    const previous = session.sheetId, { studio, unitId } = session.context
    const pinned = qualifiedPivotPick(studio.getWorkbookModel(unitId)!, previous, session.reference, 'sourceReference', studio.currentUserId)
    session.sheetId = sheetId
    try {
      const displayed = session.preview.display(sheetId)
      if (request.value !== session || !session.current()) { finish(undefined, session); return false }
      if (displayed) {
        session.epoch++
        if (pinned) session.reference = pinned
        triggerRef(request); return true
      }
      session.sheetId = previous
      return false
    } catch (reason) {
      session.sheetId = previous
      reportError(session, reason)
      finish(undefined, session)
      return false
    }
  }
  function begin(reference: string): Promise<string | undefined> {
    const context = options.context()
    if (disposed || request.value || !context?.current() || !options.active()) return Promise.resolve(undefined)
    const studio = context.studio, model = studio.getWorkbookModel(context.unitId), revision = studio.getWorkbookRevision(context.unitId), userId = studio.currentUserId
    if (!model) return Promise.resolve(undefined)
    return new Promise(resolve => {
      const session: SourcePickSession = { id: ++sequence, epoch: 0, reference, sheetId: context.sheetId, context, resolve,
        current: () => !disposed && request.value === session && options.context() === context && options.active() && context.current()
          && studio.currentUserId === userId && studio.getWorkbookModel(context.unitId) === model && studio.getWorkbookRevision(context.unitId) === revision }
      request.value = session; error.value = ''
      const target = { unitId: context.unitId, sheetId: context.sheetId, userId, assertCurrent: () => {
        if (!session.current()) throw new RangeError('透视表数据源范围选择已过期。')
      } }
      try {
        const preview = options.preview(target, { stop: () => { finish(undefined, session) }, cancel: () => { if (!composing.value) finish(undefined, session) }, busy: () => composing.value,
          restore: () => {
            if (disposed || sequence !== session.id || request.value && request.value !== session || options.context() !== context
              || !options.active() || !context.current() || studio.currentUserId !== userId
              || studio.getWorkbookModel(context.unitId) !== model || studio.getWorkbookRevision(context.unitId) !== revision) {
              throw new RangeError('透视表范围选择的视口恢复已过期。')
            }
          } })
        if (request.value !== session || !session.current()) { preview?.close(); finish(undefined, session); return }
        session.preview = preview
        if (!preview || !display(sheetPivotTableReferenceSheet(model, context.sheetId, reference))) finish(undefined, session)
      } catch (reason) { reportError(session, reason); finish(undefined, session) }
    })
  }
  watch(composing, () => {
    const session = request.value
    if (session && !releasing) { session.epoch++; triggerRef(request) }
  }, { flush: 'sync' })
  function update(id: number, reference: string, preview = false): void {
    const session = request.value
    if (session?.id === id && session.current()) {
      if (!preview) session.epoch++
      session.reference = reference; error.value = ''; triggerRef(request)
    }
  }
  function pick(owner: string, range: GridRange): boolean {
    const session = request.value
    if (composing.value || !session?.current() || canvas.value?.owner !== owner) return false
    const { studio, unitId } = session.context, model = studio.getWorkbookModel(unitId)!,
      input = { startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn }
    if (!canPickSheetPivotTableRange(model, session.sheetId, input, 'sourceReference', studio.currentUserId)) return false
    update(session.id, sheetPivotTablePickedReference(model, session.sheetId, input, 'sourceReference', studio.currentUserId), true)
    return true
  }
  const canvas = computed<SheetFormulaReferenceCanvasState | undefined>(() => {
    const session = request.value
    if (!session?.current()) return
    const { studio, unitId } = session.context, model = studio.getWorkbookModel(unitId)!,
      range = sheetPivotTableRangeGuide(model, session.sheetId, session.reference, 'sourceReference', studio.currentUserId),
      epoch = session.epoch, owner = `pivot-table-source-${session.context.key}-${session.id}-${epoch}-${session.sheetId}`
    return { owner, replacing: 0, guides: range ? [{ source: 0, range: { startRow: range.startRow, endRow: range.endRow,
      startColumn: range.startCol, endColumn: range.endCol } }] : [], canSelect: value => !composing.value && request.value === session && epoch === session.epoch && session.current()
        && canPickSheetPivotTableRange(model, session.sheetId, { startRow: value.startRow, endRow: value.endRow,
          startCol: value.startColumn, endCol: value.endColumn }, 'sourceReference', studio.currentUserId),
      onPreview: value => { pick(owner, value) } }
  })
  function confirm(id: number): boolean {
    const session = request.value
    if (!session || session.id !== id || composing.value) return false
    if (!session.current()) { finish(undefined, session); return false }
    try {
      const { studio, unitId, pivotTableId } = session.context, model = studio.getWorkbookModel(unitId)!, report = model.pivotTables?.find(item => item.id === pivotTableId)
      if (!report) throw new Error('数据透视表已被删除。')
      const reference = qualifiedPivotPick(model, session.sheetId, session.reference, 'sourceReference', studio.currentUserId)
      if (!reference) throw new RangeError('请选择一个可查看的数据源范围。')
      prepareSheetPivotTablePanelSource(model, report, reference, studio.currentUserId)
      return finish(reference, session)
    } catch (reason) { reportError(session, reason); return false }
  }
  watch(() => {
    const session = request.value, context = options.context()
    if (!session || !context || context.studio.isDisposed) return [context, options.active()]
    return [context, options.active(), context.studio.currentUserId, context.studio.workbenchNavigationGeneration,
      context.studio.getWorkbookRevision(context.unitId), context.studio.editor.history.captureSavepoint(context.unitId).generation]
  }, () => { if (!releasing && request.value && !request.value.current()) finish() }, { flush: 'sync' })
  onScopeDispose(() => { finish(); disposed = true })
  function cancel(id?: number) {
    if (id === undefined || request.value?.id === id && !composing.value) finish()
  }
  function composition(id: number, value: boolean) { if (request.value?.id === id) composing.value = value }
  return { request, error, composing, canvas, begin, display, update, pick, confirm, cancel, composition }
}
