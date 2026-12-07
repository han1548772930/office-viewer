import { onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { Disposable } from '../../api/events.ts'
import { createStudioComputeClient } from '../../api/office-compute-service.ts'
import { captureSheetFunctionPreviewContext } from '../../api/sheet-function-preview-context.ts'
import { OfficeComputeClient } from '../../compute/client.ts'
import { ComputeError } from '../../compute/errors.ts'
import type { WorkbookModel } from '../../domain/model.ts'
import { parseCellKey, type ExcelWorkbookView } from '../../services/excelViewAdapter.ts'
import { prepareSheetViewFormulaModels } from '../../features/sheet-workbench/sheet-view-formulas.ts'
import type { SheetExternalFormulaRange } from '../../features/sheet-workbench/sheet-formula-external-reference.ts'
import { SheetFunctionPreviewService, type SheetFunctionPreviewContext, type SheetFunctionPreviewRequest,
  type SheetFunctionPreviewState } from '../../features/sheet-workbench/sheet-function-preview.ts'
import { workbookFormulaClock } from '../../features/formula/workbook-formula-clock.ts'

export interface SheetFunctionPanelTarget {
  studio?: OfficeStudio
  unitId?: string
  sheetId: string
  key: string
  revision: number
  userId: string
  model?: WorkbookModel
  historyOwner?: object
  historyGeneration?: number
  standaloneOwner?: object
}
interface SheetFunctionPreviewHost {
  studio(): OfficeStudio | undefined
  view(): ExcelWorkbookView
  target(): SheetFunctionPanelTarget | undefined
  request(): SheetFunctionPreviewRequest | undefined
  references(): readonly SheetExternalFormulaRange[]
  open(): boolean
  active(): boolean
  current(): boolean
  userId(): string
  region(): string
  epoch(): number
  standaloneOwner(): object
  standaloneRevision(): number
  standaloneDocumentId: string
}

/** Each mounted wizard has one independently disposable compute owner. */
export function useSheetFunctionPreview(options: SheetFunctionPreviewHost) {
  const state = shallowRef<SheetFunctionPreviewState>(), refresh = ref(0)
  let service: SheetFunctionPreviewService | undefined, serviceStudio: OfficeStudio | undefined, generation = 0
  const disposeService = () => { service?.dispose(); service = undefined; serviceStudio = undefined }
  const computeService = (studio?: OfficeStudio) => {
    if (service && serviceStudio === studio) return service
    disposeService(); serviceStudio = studio
    return service = new SheetFunctionPreviewService(studio ? createStudioComputeClient(studio) : new OfficeComputeClient())
  }
  const liveModel = () => { const target = options.target(); return target?.unitId ? options.studio()?.getWorkbookModel(target.unitId) : undefined }
  watch([options.studio, options.view, options.target, liveModel, options.request, options.references, options.open,
    options.active, options.current, options.userId, options.region, options.epoch, options.standaloneOwner,
    options.standaloneRevision, refresh], (_values, _previous, onCleanup) => {
    const currentGeneration = ++generation, request = options.request(), target = options.target(), studio = options.studio()
    state.value = undefined
    if (!options.open() || service && serviceStudio !== studio) disposeService()
    if (!request || !target || !options.open() || !options.active() || !options.current()) return
    const point = parseCellKey(target.key)
    if (!point) return
    const controller = new AbortController()
    let context: SheetFunctionPreviewContext | undefined, subscription: Disposable | undefined
    const checkCurrent = () => {
      if (controller.signal.aborted || generation !== currentGeneration || options.request() !== request || options.target() !== target
        || options.studio() !== studio || !options.open() || !options.active() || !options.current()) {
        throw new ComputeError('COMPUTE_STALE_RESULT', '函数预览草稿或目标已改变')
      }
    }
    const timer = setTimeout(() => { void calculate() }, 120)
    onCleanup(() => { clearTimeout(timer); controller.abort(); subscription?.dispose(); context?.dispose() })
    state.value = { request, status: 'pending' }
    const calculate = async (): Promise<void> => {
      try {
        checkCurrent()
        if (studio && target.unitId && target.model) {
          const model = studio.getWorkbookModel(target.unitId)
          if (!model || !target.historyOwner || target.historyGeneration === undefined) throw new ComputeError('COMPUTE_STALE_RESULT', '函数预览作者所有权缺失')
          context = captureSheetFunctionPreviewContext(studio, { unitId: target.unitId, sheetId: target.sheetId,
            row: point.row, column: point.col, modelRevision: target.revision, userId: target.userId,
            model, historyOwner: target.historyOwner, historyGeneration: target.historyGeneration }, options.references(), checkCurrent)
        } else {
          const view = options.view(), owner = options.standaloneOwner(), revision = options.standaloneRevision()
          const user = options.userId(), region = options.region(), documentId = target.unitId ?? options.standaloneDocumentId
          let disposed = false
          const invalidationStops = new Set<() => void>()
          const assertCurrent = () => {
            checkCurrent()
            if (disposed || options.view() !== view || options.standaloneOwner() !== owner || options.standaloneRevision() !== revision
              || options.userId() !== user || options.region() !== region) throw new ComputeError('COMPUTE_STALE_RESULT', '独立工作簿预览来源已改变')
          }
          context = { documentId, modelRevision: revision, owner, sheetId: target.sheetId, row: point.row, column: point.col,
            userId: user, region, clock: workbookFormulaClock(view), assertCurrent, dispose: () => {
              disposed = true; for (const stop of invalidationStops) stop(); invalidationStops.clear()
            }, onInvalidated: callback => {
              if (disposed) { callback(); return { dispose() {} } }
              // Created after debounce, so this watcher belongs to the read
              // lease and is explicitly stopped instead of relying on setup.
              const stop = watch([options.view, options.standaloneOwner, options.standaloneRevision, options.userId,
                options.region, options.epoch, options.current], () => {
                try { assertCurrent() } catch { callback() }
              }, { flush: 'sync' })
              invalidationStops.add(stop)
              return { dispose: () => { stop(); invalidationStops.delete(stop) } }
            }, prepareExpressions: async (formulas, check) => {
              check(); assertCurrent()
              const prepared = prepareSheetViewFormulaModels(view, undefined, region).workbook
              check(); assertCurrent()
              return { workbook: prepared.id === documentId ? prepared : { ...prepared, id: documentId }, formulas: [...formulas] }
            } }
        }
        subscription = context.onInvalidated(() => {
          if (controller.signal.aborted || generation !== currentGeneration) return
          controller.abort(); state.value = undefined; refresh.value++
        })
        const result = await computeService(studio).calculate(request, context, controller.signal)
        checkCurrent(); context.assertCurrent()
        state.value = { request: request, status: 'ready', result }
      } catch (error) {
        if (controller.signal.aborted || generation !== currentGeneration || options.request() !== request || !options.current()) return
        state.value = { request: request, status: 'error', error: error instanceof Error ? error.message : '无法计算函数预览。' }
      }
    }
  }, { immediate: true, flush: 'sync' })
  onBeforeUnmount(() => { generation++; state.value = undefined; disposeService() })
  return { state }
}
