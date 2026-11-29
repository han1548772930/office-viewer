import { computed, nextTick, onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { bindSheetWatermarkEditor } from '../../api/sheet-watermark-editors.ts'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import type { SheetWatermarkModel, SheetWatermarkUser } from '../../domain/sheet-watermark.ts'
import type { SheetImageResource } from '../../domain/sheet-images.ts'
import { createBlankWorkbook } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { applyExcelWorkbookView, toExcelWorkbookView, type ExcelWorkbookView } from '../../services/excelViewAdapter.ts'
import { canEditWorksheetProtection, canViewWorksheetProtection } from '../../features/sheet-protection/range-protection.ts'
import { prepareSheetImageFiles } from '../../features/sheet-images/sheet-image-io.ts'
import { normalizeSheetWatermark } from '../../features/sheet-watermark/sheet-watermark-model.ts'
import { prepareSheetWatermarkImage } from '../../features/sheet-watermark/sheet-watermark-io.ts'
import { SHEET_WATERMARK_COMMANDS, sheetWatermarkCommandInput, type SheetWatermarkTarget } from '../../features/sheet-watermark/sheet-watermark-commands.ts'
import { SHEET_INSTANCE_WATERMARK_COMMANDS } from '../../features/sheet-watermark/sheet-watermark-instance.ts'
import { captureSheetAxisCommandHost, type SheetAxisHostChangeOptions } from './sheet-axis-command-host.ts'

export interface SheetWatermarkEditorRequest { watermark?: SheetWatermarkModel; userId: string; user?: SheetWatermarkUser }
interface Context {
  studio(): OfficeStudio | undefined; workbook(): ExcelWorkbookView; sheetId(): string; userId(): string; active(): boolean; finishEdit(): boolean
  user?(): SheetWatermarkUser
  applyView(next: ExcelWorkbookView): void; changed(options?: SheetAxisHostChangeOptions): void; focus(): void; notify(message: string): void
}
interface Pending {
  host: ReturnType<typeof captureSheetAxisCommandHost>; input: SheetWatermarkTarget; userId: string; signature: string
  request: SheetWatermarkEditorRequest; controller?: AbortController; generation: number
}
export function useSheetWatermark(context: Context) {
  const pending = shallowRef<Pending>(), busy = ref(false), error = ref(''), preparedImage = shallowRef<SheetImageResource>()
  const request = computed(() => pending.value?.request ?? null)
  let closedCurrent: (() => boolean) | undefined
  let hostGeneration = 0
  function capture(raw?: unknown): Pending {
    const host = captureSheetAxisCommandHost(context), unitId = host.view.id ?? 'standalone-workbook'
    const supplied = raw === undefined ? {} : raw
    if (!supplied || typeof supplied !== 'object' || Array.isArray(supplied) || ![Object.prototype, null].includes(Object.getPrototypeOf(supplied))
      || Object.getOwnPropertySymbols(supplied).length || Object.values(Object.getOwnPropertyDescriptors(supplied)).some(property => !property.enumerable || !('value' in property))) throw new TypeError('水印命令参数无效。')
    const input = sheetWatermarkCommandInput({ unitId, sheetId: host.sheetId, ...supplied })
    if (!host.sameTarget() || input.unitId !== unitId || (input.sheetId ?? input.subUnitId) !== host.sheetId) throw new Error('请在目标工作簿配置水印。')
    if (input.host && (input.host.unitId !== unitId || input.host.sheetId !== host.sheetId)) throw new Error('水印编辑器宿主已经改变。')
    const studio = host.studio, revision = studio && host.view.id ? studio.getWorkbookRevision(unitId) : undefined
    const generation = studio && host.view.id ? studio.editor.history.captureSavepoint(unitId).generation : undefined
    if (input.expectedRevision !== undefined && input.expectedRevision !== revision || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== generation
      || input.expectedUserId !== undefined && input.expectedUserId !== context.userId()) throw new Error('水印目标已经改变，请重新打开编辑器。')
    const model = studio && host.view.id ? studio.getWorkbookModel(unitId) : undefined
    const watermark = model ? model.watermark : host.view.watermark
    return { host, generation: hostGeneration, userId: context.userId(), signature: JSON.stringify(host.view),
      input: { ...input, expectedRevision: revision, expectedHistoryGeneration: generation, expectedUserId: context.userId(),
        ...(host.view.id ? { host: { unitId, sheetId: host.sheetId } } : {}) },
      request: { watermark: watermark ? cloneModel(watermark) : undefined, userId: context.userId(), user: context.user?.() } }
  }
  function assertCurrent(state: Pending): void {
    const { studio, view } = state.host
    if (state.generation !== hostGeneration || !state.host.sourceCurrent() || context.userId() !== state.userId || state.controller?.signal.aborted
      || studio && view.id && (studio.getWorkbookRevision(view.id) !== state.input.expectedRevision
        || studio.editor.history.captureSavepoint(view.id).generation !== state.input.expectedHistoryGeneration)
      || !(studio && view.id) && JSON.stringify(context.workbook()) !== state.signature) throw new Error('水印内容或编辑器宿主已经改变，请重新打开。')
    for (const sheet of context.workbook().sheets) if (!canViewWorksheetProtection(sheet, state.userId) || !canEditWorksheetProtection(sheet, state.userId)) throw new Error('没有修改工作簿全部工作表水印的权限。')
  }
  function cancel(): void {
    const state = pending.value; state?.controller?.abort(); pending.value = undefined; preparedImage.value = undefined; busy.value = false
    if (state) { const current = state.host.publishedCurrent(), generation = state.generation; closedCurrent = () => generation === hostGeneration && current() }
  }
  function afterClose(): void { const current = closedCurrent; closedCurrent = undefined; void nextTick(() => { if (current?.() && !pending.value) context.focus() }) }
  function open(raw?: unknown): boolean {
    if (pending.value || !context.active() || !context.finishEdit()) return false
    const state = capture(raw); assertCurrent(state)
    pending.value = state; closedCurrent = undefined; error.value = ''; preparedImage.value = undefined; return true
  }
  function publish(state: Pending, watermark?: SheetWatermarkModel): boolean {
    assertCurrent(state)
    const { host } = state, studio = host.studio
    let changed = true
    if (studio && host.view.id) {
      changed = studio.executeCommandSync(watermark ? SHEET_WATERMARK_COMMANDS.set : SHEET_WATERMARK_COMMANDS.remove,
        bindWorkbookCommandGuard({ ...state.input, ...(watermark ? { watermark } : {}) }, () => assertCurrent(state))) === true
      const revision = state.input.expectedRevision! + (changed ? 1 : 0), model = studio.getWorkbookModel(host.view.id)
      const current = () => host.sameTarget() && state.generation === hostGeneration && context.userId() === state.userId
        && studio.getWorkbookRevision(host.view.id!) === revision && studio.editor.history.captureSavepoint(host.view.id!).generation === state.input.expectedHistoryGeneration
        && studio.getWorkbookModel(host.view.id!) === model
      if (!model || !current()) return changed
      const next = toExcelWorkbookView(model), signature = changed ? JSON.stringify(next) : state.signature
      if (changed) { if (!current()) return changed; context.applyView(next) }
      const published = host.publishedCurrent(revision), valid = () => current() && published() && JSON.stringify(context.workbook()) === signature
      closedCurrent = valid
      if (changed && valid()) context.changed({ current: valid, syncSelection: false })
    }
    else {
      const model = applyExcelWorkbookView(createBlankWorkbook(host.view.name), host.view)
      if (JSON.stringify(model.watermark) === JSON.stringify(watermark)) { closedCurrent = host.publishedCurrent(); return false }
      if (watermark) model.watermark = normalizeSheetWatermark(watermark); else delete model.watermark
      const view = toExcelWorkbookView(model); if (!host.view.id) delete view.id
      if (!watermark) view.watermark = null
      const signature = JSON.stringify(view)
      assertCurrent(state); context.applyView(view)
      const published = host.publishedCurrent(), current = () => state.generation === hostGeneration && context.userId() === state.userId && published()
        && JSON.stringify(context.workbook()) === signature
      closedCurrent = current
      if (current()) context.changed({ current, syncSelection: false })
    }
    return changed
  }
  async function prepareImage(files: readonly File[]): Promise<void> {
    const state = pending.value
    if (!state) return
    state.controller?.abort(); state.controller = undefined
    if (!files.length) { preparedImage.value = undefined; busy.value = false; error.value = ''; return }
    if (files.length !== 1) { error.value = '一次请选择一张水印图片。'; busy.value = false; return }
    const controller = state.controller = new AbortController(); busy.value = true; error.value = ''
    try {
      assertCurrent(state)
      const resources = await prepareSheetImageFiles(files, { signal: controller.signal, current: () => pending.value === state && !controller.signal.aborted && state.host.sourceCurrent() })
      assertCurrent(state); if (pending.value === state && state.controller === controller) preparedImage.value = resources[0]
    } catch (reason: unknown) { if (pending.value === state && !controller.signal.aborted) error.value = reason instanceof Error ? reason.message : '无法读取水印图片。' }
    finally { if (pending.value === state && state.controller === controller) { state.controller = undefined; busy.value = false } }
  }
  async function confirm(value: SheetWatermarkModel): Promise<void> {
    const state = pending.value
    if (!state || busy.value) return
    const controller = state.controller = new AbortController(); busy.value = true; error.value = ''
    try {
      assertCurrent(state)
      const watermark = await prepareSheetWatermarkImage(value, { signal: controller.signal, current: () => pending.value === state && state.host.sourceCurrent() })
      assertCurrent(state); publish(state, watermark)
      if (pending.value === state) { pending.value = undefined; preparedImage.value = undefined }
    } catch (reason: unknown) { if (pending.value === state && !controller.signal.aborted) error.value = reason instanceof Error ? reason.message : '无法保存水印。' }
    finally { if (state.controller === controller) { state.controller = undefined; busy.value = false } }
  }
  async function run(command: string, raw?: unknown): Promise<void> {
    if (!context.active() || busy.value || pending.value && command !== SHEET_INSTANCE_WATERMARK_COMMANDS.reset || !context.finishEdit()) return
    try {
      if (command === SHEET_INSTANCE_WATERMARK_COMMANDS.reset) { context.studio()?.executeCommandSync(command, {}); return }
      if (command === SHEET_WATERMARK_COMMANDS.open) {
        const state = capture(raw); assertCurrent(state)
        if (state.host.studio && state.host.view.id) state.host.studio.executeCommandSync(command, state.input)
        else open(state.input)
      } else if (command === SHEET_WATERMARK_COMMANDS.remove) { const state = capture(raw); publish(state); if (state.host.sameTarget()) context.focus() }
    } catch (reason: unknown) { context.notify(reason instanceof Error ? reason.message : '无法修改水印。') }
  }
  watch([context.studio, () => context.workbook().id], ([studio, unitId], _previous, onCleanup) => {
    if (!studio || !unitId) return
    const owner = bindSheetWatermarkEditor(studio, unitId, open)
    onCleanup(() => { owner.dispose(); cancel() })
  }, { immediate: true, flush: 'sync' })
  watch([context.studio, context.active, () => context.workbook().id, context.sheetId, context.userId, () => JSON.stringify(context.user?.() ?? null)], () => {
    hostGeneration++; cancel(); closedCurrent = undefined
  }, { flush: 'sync' })
  onScopeDispose(cancel)
  return { request, pending, busy, error, preparedImage, run, confirm, cancel, prepareImage, afterClose }
}
