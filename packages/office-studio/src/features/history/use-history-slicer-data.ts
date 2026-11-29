import { computed, onScopeDispose, ref, toRaw, watch } from 'vue'
import type { SlicerModel, WorkbookModel } from '../../domain/model'
import { SpreadsheetGeometry, type SpreadsheetRenderSheet } from '../../rendering/spreadsheet/layout'
import { SlicerCanvasDataCache, type SlicerCanvasDataOwner } from '../slicer/slicer-canvas-data'
import { SlicerMemberQueryService } from '../slicer/slicer-member-query'
import { slicerDrawingGeometry } from '../slicer/slicer-drawing'
import { slicerMemberViewport } from '../slicer/slicer-member-viewport'
import { assertSlicerSourceReadPermission, assertSlicerViewPermission } from '../slicer/slicer-permissions'
import { SlicerConnectionError } from '../slicer/slicer-connections'
import type { SlicerCanvasControl } from '../slicer/slicer-renderer'

export interface HistorySlicerDataContext {
  workbook(): WorkbookModel | undefined
  sheet(): SpreadsheetRenderSheet | undefined
  revision(): number
  userId(): string
  locale(): string
}

/** The historical model is immutable. Its reads use the same bounded query
 * engine as the live workbench with a separate cache, task owner and lifetime. */
export function useHistorySlicerData(context: HistorySlicerDataContext) {
  const instance = Object.freeze({}), changed = ref(0), windows = ref(new Map<string, number>())
  const query = new SlicerMemberQueryService(), cache = new SlicerCanvasDataCache({ onChange: () => { changed.value++ } })
  let generation = 0, disposed = false, owner: SlicerCanvasDataOwner | undefined
  const models = computed(() => {
    const workbook = context.workbook(), sheet = context.sheet()
    if (!workbook || !sheet) return []
    return (workbook.slicers ?? []).filter(model => model.hostSheetId === sheet.id).flatMap(model => {
      try { assertSlicerViewPermission(workbook, model, context.userId(), false); return [model] }
      catch (reason) { if (reason instanceof SlicerConnectionError) return []; throw reason }
    })
  })
  function windowFor(model: SlicerModel) {
    const sheet = context.sheet()
    if (!sheet) return undefined
    const geometry = slicerDrawingGeometry(model, new SpreadsheetGeometry(sheet))
    return slicerMemberViewport(model, geometry.width, geometry.height, cache.state(model.id).total,
      windows.value.get(model.id) ?? model.startItem ?? 0)
  }
  function request(id: string, start?: number, count?: number): void {
    const model = models.value.find(model => model.id === id)
    if (!model || !owner) return
    if (model.type === 'timeline') { cache.request(id); return }
    if (start !== undefined) {
      if (!Number.isSafeInteger(start) || start < 0) throw new RangeError('历史切片器成员起点无效。')
      if (windows.value.get(id) !== start) windows.value = new Map(windows.value).set(id, start)
    }
    const target = windowFor(model)
    if (target) cache.request(id, target.start, count ?? target.count)
  }
  watch(() => [context.workbook(), context.sheet()?.id, context.revision(), context.userId(), context.locale()] as const,
    ([model, sheetId, revision, userId, locale]) => {
      const publication = ++generation, workbook = model ? toRaw(model) : undefined
      windows.value = new Map()
      owner = workbook && sheetId ? { instance, model: workbook, unitId: workbook.id!, sheetId,
        revision, historyGeneration: publication, userId, locale, assertCurrent: () => {
          if (disposed || generation !== publication || toRaw(context.workbook()) !== workbook || context.sheet()?.id !== sheetId
            || context.revision() !== revision || context.userId() !== userId || context.locale() !== locale) throw new Error('历史切片器版本或读取上下文已更改。')
        } } : undefined
      cache.reset(owner)
      if (!owner || !workbook) return
      const captured = owner
      for (const model of models.value) {
        const current = () => { captured.assertCurrent(); assertSlicerSourceReadPermission(workbook, model, userId) }
        const readContext = { unitId: captured.unitId, baseRevision: revision, locale, assertCurrent: current }
        cache.bind(model.id, model.type, {
          members: (start, count, signal) => query.getDisplayMemberWindow(workbook, model, { start, count, signal }, readContext),
          metadata: signal => query.getSourceMetadata(workbook, model, readContext, signal), assertCurrent: current,
        })
        request(model.id)
      }
    }, { immediate: true, flush: 'sync' })
  watch(changed, () => { for (const model of models.value) request(model.id) }, { flush: 'post' })
  const controls = computed<SlicerCanvasControl[]>(() => {
    void changed.value
    return models.value.map(model => {
      const state = cache.state(model.id), target = windowFor(model)
      if (model.type === 'timeline') return { model, items: [], styleOwner: context.workbook(),
        timeline: state.metadata?.timeline ?? { interactive: false }, dataStatus: state }
      const start = target?.start ?? 0, count = target?.count ?? 1
      return { model: { ...model, startItem: start }, items: [], styleOwner: context.workbook(),
        memberWindow: cache.read(model.id, start, count) ?? { start, total: state.total ?? 0, items: [] }, dataStatus: state }
    })
  })
  function retry(id: string): void { cache.retry(id) }
  onScopeDispose(() => { disposed = true; generation++; cache.dispose(); query.dispose(); windows.value = new Map() })
  return { controls, request, retry }
}
