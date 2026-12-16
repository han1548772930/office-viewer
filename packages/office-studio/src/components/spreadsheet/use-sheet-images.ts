import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { createSheetImageCropReader, SheetImageCanvasHostKey, type SheetImagePopupTransform } from './sheet-image-canvas-host.ts'
import { FLIP_SHEET_DRAWINGS, RESET_SHEET_IMAGE_SIZE, SET_SHEET_DRAWING_PLACEMENT, type SheetDrawingPlacementInput } from '../../api/sheet-image-commands.ts'
import { sheetImagePanelChanges, sheetImagePanelSelectionChanges, type SheetImagePanelSelectionChanges } from '../../features/sheet-images/sheet-image-panel-selection.ts'
import { sheetImageAnchorTargets } from '../../features/sheet-images/sheet-image-anchor-selection.ts'
import { SheetImageOpacityKey } from './sheet-image-opacity-key.ts'
import { bindSheetImageOpacityPreview, type SheetImageOpacityPreview } from '../../features/sheet-images/sheet-image-opacity-preview.ts'
import { SheetImageSavePreviewKey } from './sheet-image-save-preview.ts'
import { computed, nextTick, provide, onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { bindSheetImagePicker } from '../../api/sheet-image-pickers.ts'
import { bindSheetImageEditor } from '../../api/sheet-image-editors.ts'
import { bindSheetImageSaver, type SheetImageSaveAction } from '../../api/sheet-image-savers.ts'
import { bindSheetImageCropper } from '../../api/sheet-image-croppers.ts'
import { bindSheetImageSelection } from '../../api/sheet-image-selection.ts'
import { sheetImageAlignTypeForOperation, SHEET_IMAGE_ALIGN_OPERATIONS, type SheetImageAlignType } from '../../features/sheet-images/sheet-image-selection.ts'
import { SHEET_IMAGE_CROP_OPERATIONS, type SheetImageCropOperation, type SheetImageCropResult } from '../../features/sheet-images/sheet-image-crop-session.ts'
import type { SheetCellImage, SheetFloatingImage, SheetImageResource } from '../../domain/sheet-images.ts'
import { createBlankWorkbook } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { applyExcelWorkbookView, cellKey, parseCellKey, toExcelWorkbookView, type ExcelWorkbookView } from '../../services/excelViewAdapter.ts'
import { canEditProtectedRanges, canEditWorksheetProtection, canViewProtectedRanges, canViewWorksheetProtection } from '../../features/sheet-protection/range-protection.ts'
import { assertSheetRangeChangedValuesValid } from '../../features/sheet-workbench/sheet-range-editor-validation.ts'
import { prepareSheetImageFiles, prepareSheetImageResources, prepareSheetImageUrl } from '../../features/sheet-images/sheet-image-io.ts'
import { collectSheetCellImages, createSheetImageSaveRequest, sheetImageNameColumnRange, sheetImageSaveConfig, sheetImageSaveReadRanges, validateSheetImageSaveConfig,
  type SheetImageSaveConfig, type SheetImageSaveRequest } from '../../features/sheet-images/sheet-image-save.ts'
import { saveSheetImageFiles } from '../../features/sheet-images/sheet-image-save-platform.ts'
import type { CellRange } from '../../domain/model.ts'
import { formatProtectionRange } from '../../features/sheet-protection/range-protection.ts'
import { applySheetImagePlan, planSheetImageCommand, sheetImageCommandInput, SHEET_IMAGE_COMMANDS,
  type SheetImageCommandId, type SheetImageCommandInput } from '../../features/sheet-images/sheet-image-commands.ts'
import { captureSheetAxisCommandHost, type SheetAxisHostChangeOptions } from './sheet-axis-command-host.ts'
import { sheetImagePlanAffectedRanges } from '../../features/sheet-images/sheet-image-transaction.ts'
import { sheetClipboardObjectAxes, sheetClipboardObjectRange } from '../../features/sheet-workbench/sheet-clipboard-object-geometry.ts'
import { sheetImageClipboardBounds } from '../../features/sheet-images/sheet-image-clipboard.ts'
import type { SheetImageAxes } from '../../features/sheet-images/sheet-image-placement.ts'
import { finishSheetDrawingHostEdit } from './sheet-drawing-command-host.ts'

interface SheetImageUiContext {
  studio(): OfficeStudio | undefined
  workbook(): ExcelWorkbookView
  sheetId(): string
  selectedKey(): string
  ranges(): CellRange[]
  userId(): string
  region?(): string
  active(): boolean
  revision?(): number
  historyGeneration?(): number
  finishEdit(): boolean
  prepareView?(view: ExcelWorkbookView, previous: ExcelWorkbookView): ExcelWorkbookView | Promise<ExcelWorkbookView>
  applyView(view: ExcelWorkbookView): void
  changed(options?: SheetAxisHostChangeOptions): void
  notify(message: string): void
  focus(): void
  crop?(id: SheetImageCropOperation, input: SheetImageCommandInput): SheetImageCropResult
}
interface CapturedImageHost {
  host: ReturnType<typeof captureSheetAxisCommandHost>
  input: SheetImageCommandInput
  signature: string
  model?: ReturnType<OfficeStudio['getWorkbookModel']>
  userId: string
  generation: number
}
export interface SheetImagePickerRequest { kind: 'floating' | 'cell' | 'background'; multiple: boolean; target: string }
interface PendingImagePicker extends CapturedImageHost {
  commandId: SheetImageCommandId
  request: SheetImagePickerRequest
  resolve(resources: readonly SheetImageResource[] | null): void
  controller?: AbortController
}
export interface SheetImageEditorRequest {
  commitProperty?(changes: SheetImagePanelSelectionChanges): Promise<SheetFloatingImage | undefined>
  arrange?(type: 0 | 1 | 2 | 3): Promise<void>; anchorIds?: readonly string[]; image: SheetCellImage | SheetFloatingImage; row?: number; column?: number; axes?: SheetImageAxes }
interface PendingImageEditor extends CapturedImageHost { request: SheetImageEditorRequest; controller?: AbortController }
interface PendingImageSave extends CapturedImageHost { request: SheetImageSaveRequest; save: SheetImageSaveAction; resolve(saved: boolean): void; controller?: AbortController }

export function useSheetImages(context: SheetImageUiContext) {
  const pending = shallowRef<PendingImagePicker>(), editor = shallowRef<PendingImageEditor>(), saving = shallowRef<PendingImageSave>(), imageError = ref(''), busy = ref(false), progress = ref('')
  const selectedImageIds = ref<string[]>([]), selectedImageId = computed<string | undefined>({ get: () => selectedImageIds.value.at(-1), set: id => { selectedImageIds.value = id ? [id] : [] } })
  let generation = 0, dialogGeneration = 0, closeCurrent: (() => boolean) | undefined
  const pickerRequest = computed(() => pending.value?.request ?? null), editorRequest = computed(() => editor.value?.request ?? null)
  const saveRequest = computed(() => saving.value?.request ?? null)
  const cropReader = createSheetImageCropReader()
  provide(SheetImageCanvasHostKey, {
    bindCrop(read) {
      const studio = context.studio(), unitId = context.workbook().id
      if (!studio || !unitId || studio.isDisposed || !studio.getWorkbookModel(unitId)) return () => {}
      const model = studio.getWorkbookModel(unitId), revision = studio.getWorkbookRevision(unitId)
      const history = studio.editor.history.captureSavepoint(unitId).generation, ownerGeneration = generation
      return cropReader.bind(() => !studio.isDisposed && context.studio() === studio && generation === ownerGeneration
        && studio.getWorkbookModel(unitId) === model && studio.getWorkbookRevision(unitId) === revision
        && studio.editor.history.captureSavepoint(unitId).generation === history ? read() : undefined)
    },
    transform(target, action) {
      if (!context.studio() || !context.workbook().id) return false
      // Rejections in a managed host must never fall through to the local mutation.
      if (!context.active() || pending.value || editor.value || saving.value || !finishEdit()) return true
      try {
        const state = capture(target)
        if (selectedImageIds.value.length !== 1 || selectedImageId.value !== target.imageId) return true
        void runCaptured(state, SHEET_IMAGE_COMMANDS.updateBatch, state.input, undefined, action).catch((reason: unknown) => {
          if (state.host.sameTarget() && state.userId === context.userId()) context.notify(reason instanceof Error ? reason.message : '图片变换失败。')
        })
      } catch (reason) { context.notify(reason instanceof Error ? reason.message : '图片变换失败。') }
      return true
    },
  })
  const opacity = shallowRef<{ drawingId: string; opacity: number; current: () => boolean }>()
  function currentVersion(state: CapturedImageHost): boolean {
    const { studio } = state.host, unit = state.input.unitId
    return !state.input.signal?.aborted && state.generation === generation && state.host.sameTarget() && state.userId === context.userId()
      && (studio && unit ? studio.getWorkbookModel(unit) === state.model && studio.getWorkbookRevision(unit) === state.input.expectedRevision
        && studio.editor.history.captureSavepoint(unit).generation === state.input.expectedHistoryGeneration
        : context.revision?.() === state.input.expectedRevision && context.historyGeneration?.() === state.input.expectedHistoryGeneration)
  }
  function externalPreview(input: SheetImageOpacityPreview): boolean {
    const host = captureSheetAxisCommandHost(context), { studio } = host
    if (!studio || !host.sameTarget() || input.unitId !== host.view.id || input.subUnitId !== host.sheetId
      || editor.value || pending.value || saving.value) return false
    const model = studio.getWorkbookModel(input.unitId), sheet = model?.sheets.find(item => item.id === input.subUnitId)
    const image = sheet?.images?.find(item => item.id === input.drawingId), user = context.userId()
    if (!model || !sheet || !image || image.visible === false || !canViewWorksheetProtection(sheet, user)) return false
    const range = sheetClipboardObjectRange(model, sheet.id, sheetImageClipboardBounds(model, sheet, image))
    if (!canViewProtectedRanges(sheet, [range], user)) return false
    const revision = studio.getWorkbookRevision(input.unitId), owner = generation
    opacity.value = image.opacity === input.opacity ? undefined : { drawingId: image.id, opacity: input.opacity,
      current: () => owner === generation && host.sameTarget() && context.userId() === user && studio.getWorkbookModel(input.unitId) === model
        && studio.getWorkbookRevision(input.unitId) === revision }
    return true
  }
  provide(SheetImageOpacityKey, {
    preview(request, value) {
      const state = editor.value
      if (!state || request !== state.request || busy.value || !('anchor' in request.image) || !Number.isFinite(value) || !currentVersion(state)) return
      opacity.value = { drawingId: request.image.id, opacity: Math.max(0, Math.min(1, value)), current: () => editor.value === state && currentVersion(state) }
    },
    current(sheetId, userId) {
      const value = opacity.value
      return value && sheetId === context.sheetId() && userId === context.userId() && value.current() ? value : undefined
    },
  })
  watch(editor, (state, _previous, onCleanup) => {
    opacity.value = undefined
    const signal = state?.input.signal
    if (!signal) return
    const cancel = () => { if (editor.value === state) cancelEditor() }
    signal.addEventListener('abort', cancel, { once: true })
    onCleanup(() => signal.removeEventListener('abort', cancel))
    if (signal.aborted) cancel()
  }, { flush: 'sync' })
  watch(() => { const state = editor.value; return !!state && !busy.value && !currentVersion(state) }, stale => {
    if (stale) cancelEditor()
  }, { flush: 'sync' })
  watch(() => opacity.value?.current(), current => { if (current === false) opacity.value = undefined }, { flush: 'sync' })
  const nameColumn = ref<number>()
  provide(SheetImageSavePreviewKey, {
    set(request, column) {
      if (request === saving.value?.request) nameColumn.value = column
    },
    range(sheetId, userId) {
      const state = saving.value, column = nameColumn.value
      if (!state || column === undefined || state.userId !== userId || state.host.sheetId !== sheetId || !context.active()) return
      return sheetImageNameColumnRange(state.request, column)
    },
  })
  watch(saving, () => { nameColumn.value = undefined }, { flush: 'sync' })
  // A save dialog contains permission-filtered filenames. Do not keep the
  // snapshot visible while a replacement model or another revision is active.
  watch(() => {
    const state = saving.value
    if (!state) return
    const { studio } = state.host, unit = state.input.unitId
    if (studio && unit) return studio.isDisposed || studio.getWorkbookModel(unit) !== state.model
      || studio.getWorkbookRevision(unit) !== state.input.expectedRevision
    return context.revision?.() !== state.input.expectedRevision || context.historyGeneration?.() !== state.input.expectedHistoryGeneration
  }, stale => { if (stale) cancelSave() }, { flush: 'sync' })
  function finishEdit(): boolean {
    const ownerGeneration = generation
    return finishSheetDrawingHostEdit(context) && ownerGeneration === generation
  }
  function capture(params?: unknown, readOnly = false): CapturedImageHost {
    const input = sheetImageCommandInput(params), host = captureSheetAxisCommandHost(context), { view, studio, sheetId } = host
    if (!host.sameTarget() || input.unitId !== undefined && input.unitId !== view.id || (input.sheetId ?? input.subUnitId ?? sheetId) !== sheetId) throw new Error('请在目标工作表操作图片。')
    const sheet = view.sheets.find(item => item.id === sheetId)
    if (!sheet || !canViewWorksheetProtection(sheet, context.userId()) || !readOnly && !canEditWorksheetProtection(sheet, context.userId())) throw new Error('没有操作目标工作表图片的权限。')
    const anchor = parseCellKey(context.selectedKey()) ?? { row: 0, col: 0 }
    const revision = studio && view.id ? studio.getWorkbookRevision(view.id) : context.revision?.()
    const historyGeneration = studio && view.id ? studio.editor.history.captureSavepoint(view.id).generation : context.historyGeneration?.()
    if (input.expectedRevision !== undefined && input.expectedRevision !== revision || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== historyGeneration) throw new Error('图片目标内容或历史已更改。')
    return { host, signature: JSON.stringify(view), model: studio && view.id ? studio.getWorkbookModel(view.id) : undefined,
      userId: context.userId(), generation, input: { ...input, unitId: view.id, sheetId, row: input.row ?? anchor.row, column: input.column ?? anchor.col,
        expectedRevision: revision, expectedHistoryGeneration: historyGeneration, host: view.id ? { unitId: view.id, sheetId } : undefined } }
  }
  function assertCurrent(state: CapturedImageHost): void {
    const { host, input } = state, studio = host.studio, unitId = input.unitId
    if (state.input.signal?.aborted || state.generation !== generation || !host.sameTarget() || context.userId() !== state.userId
      || JSON.stringify(context.workbook()) !== state.signature) throw new Error('图片目标已更改，请重新打开图片工具。')
    if (studio && unitId && (studio.getWorkbookModel(unitId) !== state.model || studio.getWorkbookRevision(unitId) !== input.expectedRevision
      || studio.editor.history.captureSavepoint(unitId).generation !== input.expectedHistoryGeneration)) throw new Error('图片目标内容或历史已更改。')
    if ((!studio || !unitId) && (context.revision?.() !== input.expectedRevision
      || context.historyGeneration?.() !== input.expectedHistoryGeneration)) throw new Error('图片目标内容或历史已更改。')
  }
  function publishedImageCurrent(state: CapturedImageHost, revision?: number): () => boolean {
    const published = state.host.publishedCurrent(revision), dialog = dialogGeneration
    return () => published() && state.userId === context.userId() && state.generation === generation && dialog === dialogGeneration
      && (!state.host.studio || !state.input.unitId
        || state.host.studio.editor.history.captureSavepoint(state.input.unitId).generation === state.input.expectedHistoryGeneration)
  }
  function cancelPicker(): void {
    const state = pending.value
    state?.controller?.abort(); pending.value = undefined; state?.resolve(null); busy.value = false; progress.value = ''
    if (state) closeCurrent = publishedImageCurrent(state)
  }
  function cancelEditor(): void { const state = editor.value; state?.controller?.abort(); editor.value = undefined; busy.value = false; if (state) closeCurrent = publishedImageCurrent(state) }
  function cancelSave(): void { const state = saving.value; state?.controller?.abort(); saving.value = undefined; state?.resolve(false); busy.value = false; if (state) closeCurrent = publishedImageCurrent(state) }
  function afterClose(): void {
    const current = closeCurrent
    closeCurrent = undefined
    void nextTick(() => { if (current?.() && context.active() && !pending.value && !editor.value && !saving.value) context.focus() })
  }
  async function requestPicker(id: SheetImageCommandId, input: SheetImageCommandInput): Promise<readonly SheetImageResource[] | null> {
    if (!context.active() || !finishEdit()) return null
    const state = capture(input)
    if (pending.value || editor.value || saving.value) return null
    dialogGeneration++; closeCurrent = undefined
    const kind = id === SHEET_IMAGE_COMMANDS.insertFloat ? 'floating' : id === SHEET_IMAGE_COMMANDS.insertCell ? 'cell' : 'background'
    if (kind === 'cell' && state.host.view.sheets.find(sheet => sheet.id === state.input.sheetId)?.chartSheet) return null
    if (kind !== 'background') assertSelectionPermission(state)
    imageError.value = ''; progress.value = ''; busy.value = false
    return new Promise(resolve => {
      const cancel = () => { if (pending.value === request) cancelPicker() }
      const request: PendingImagePicker = { ...state, commandId: id, resolve: resources => { input.signal?.removeEventListener('abort', cancel); resolve(resources) },
        request: { kind, multiple: kind === 'floating', target: cellKey(state.input.row!, state.input.column!) } }
      pending.value = request; input.signal?.addEventListener('abort', cancel, { once: true })
      if (input.signal?.aborted) cancel()
    })
  }
  function assertSelectionPermission(state: CapturedImageHost): void {
    const sheet = state.host.view.sheets.find(item => item.id === state.input.sheetId)!
    const row = state.input.row!, column = state.input.column!, ranges = [{ startRow: row, endRow: row, startCol: column, endCol: column }]
    if (!canEditProtectedRanges(sheet, ranges, state.userId) || !canViewProtectedRanges(sheet, ranges, state.userId)) throw new Error('没有操作目标图片范围的权限。')
  }
  async function confirmPicker(files: readonly File[]): Promise<void> {
    const state = pending.value
    if (!state || busy.value || !files.length) return
    const controller = new AbortController(); state.controller = controller; busy.value = true; imageError.value = ''
    try {
      assertCurrent(state)
      if (!state.request.multiple && files.length > 1) throw new Error('此入口一次只能选择一张图片。')
      const resources = await prepareSheetImageFiles(files, { signal: controller.signal, current: () => { assertCurrent(state); return true },
        progress: (completed, total) => { if (pending.value === state) progress.value = `${completed} / ${total}` } })
      assertCurrent(state)
      if (pending.value !== state) return
      pending.value = undefined; closeCurrent = publishedImageCurrent(state); state.resolve(resources)
    } catch (reason: unknown) {
      if (pending.value === state && !controller.signal.aborted) imageError.value = reason instanceof Error ? reason.message : '无法读取图片。'
    } finally { if (pending.value === state || !pending.value) { busy.value = false; progress.value = '' } }
  }
  async function runCaptured(state: CapturedImageHost, commandId: SheetImageCommandId, params: SheetImageCommandInput,
    placements?: SheetDrawingPlacementInput['drawings'], transform?: SheetImagePopupTransform): Promise<boolean> {
    assertCurrent(state)
    const input = { ...state.input, ...params }, { host } = state, { studio, view } = host
    if (studio && view.id) {
      let changed: boolean
      if (transform) {
        if (!input.imageId) return false
        const drawings = [{ unitId: view.id, subUnitId: host.sheetId, drawingId: input.imageId }]
        changed = transform === 'reset'
          ? await studio.executeCommand<typeof drawings, boolean>(RESET_SHEET_IMAGE_SIZE, drawings)
          : await studio.executeCommand<{ unitId: string; drawings: typeof drawings; flipH: boolean; flipV: boolean }, boolean>(
            FLIP_SHEET_DRAWINGS, { unitId: view.id, drawings, flipH: transform === 'flipH', flipV: transform === 'flipV' })
      } else changed = placements ? await studio.executeCommand<SheetDrawingPlacementInput & Pick<SheetImageCommandInput, 'host' | 'signal'>, boolean>(
        SET_SHEET_DRAWING_PLACEMENT, { unitId: view.id, subUnitId: host.sheetId, drawings: placements, host: input.host, signal: input.signal,
          expectedRevision: input.expectedRevision, expectedHistoryGeneration: input.expectedHistoryGeneration })
        : await studio.executeCommand<SheetImageCommandInput, boolean>(commandId, input)
      if (!changed) return false
      const model = studio.getWorkbookModel(view.id)
      if (!model || !host.sameTarget() || state.userId !== context.userId() || state.generation !== generation || studio.getWorkbookRevision(view.id) !== input.expectedRevision! + 1 ||
        studio.editor.history.captureSavepoint(view.id).generation !== input.expectedHistoryGeneration) return true
      const next = toExcelWorkbookView(model), signature = JSON.stringify(next)
      context.applyView(next)
      const published = publishedImageCurrent(state, input.expectedRevision! + 1)
      const current = () => published() && studio.getWorkbookModel(view.id!) === model
        && studio.editor.history.captureSavepoint(view.id!).generation === input.expectedHistoryGeneration && JSON.stringify(context.workbook()) === signature
      closeCurrent = current
      if (current()) context.changed({ syncSelection: false, current })
      return true
    }
    if (transform) return false
    const region = context.region?.()
    const before = applyExcelWorkbookView(createBlankWorkbook(), view, region), candidate = cloneModel(before), sheet = candidate.sheets.find(item => item.id === host.sheetId)!
    const row = input.row!, column = input.column!, merge = sheet.mergedRanges.find(range => row >= range.startRow && row <= range.endRow && column >= range.startCol && column <= range.endCol)
    const isCell = commandId === SHEET_IMAGE_COMMANDS.insertCell || (commandId === SHEET_IMAGE_COMMANDS.update || commandId === SHEET_IMAGE_COMMANDS.remove) && !sheet.images?.some(image => image.id === input.imageId)
    const anchor = isCell && merge ? { row: merge.startRow, column: merge.startCol } : { row, column }
    const plan = planSheetImageCommand(sheet, commandId, { ...input, row: anchor.row, column: anchor.column }, anchor, sheet.cells[`${anchor.row}:${anchor.column}`]?.image, sheetClipboardObjectAxes(candidate, sheet))
    const ranges = [...sheetImagePlanAffectedRanges(candidate, sheet, plan), ...(plan.cell && merge ? [merge] : [])]
    if (!canViewProtectedRanges(sheet, ranges, state.userId) || !canEditProtectedRanges(sheet, ranges, state.userId)) throw new Error('没有操作目标图片范围的权限。')
    if (!plan.changed) return false
    applySheetImagePlan(sheet, plan)
    if (plan.cell) assertSheetRangeChangedValuesValid(before.sheets.find(item => item.id === sheet.id)!, candidate, sheet.id,
      { userId: state.userId, region })
    const detached = toExcelWorkbookView(candidate), next = await (context.prepareView?.(detached, cloneModel(view)) ?? detached)
    if (view.id === undefined) delete next.id
    else next.id = view.id
    assertCurrent(state)
    if (input.signal?.aborted) return false
    if (!host.sourceCurrent()) throw new Error('图片工作簿宿主已替换。')
    const signature = JSON.stringify(next)
    context.applyView(next)
    const published = publishedImageCurrent(state), current = () => published() && JSON.stringify(context.workbook()) === signature
    closeCurrent = current
    if (current()) context.changed({ syncSelection: false, current })
    return true
  }
  let cropOperation = 0
  async function sendCrop(state: CapturedImageHost, id: SheetImageCropOperation, input: SheetImageCommandInput): Promise<boolean> {
    assertCurrent(state)
    if (state.host.studio && state.input.unitId) return state.host.studio.executeCommand<SheetImageCommandInput, boolean>(id, input)
    const result = context.crop?.(id, input)
    if (!result?.handled) return false
    assertCurrent(state)
    return result.image ? runCaptured(state, SHEET_IMAGE_COMMANDS.updateBatch, { ...input, images: [result.image] }) : true
  }
  async function runCrop(state: CapturedImageHost, id: SheetImageCropOperation, input: SheetImageCommandInput): Promise<boolean> {
    const operation = ++cropOperation
    if (id !== SHEET_IMAGE_CROP_OPERATIONS.auto || !input.isAuto) return sendCrop(state, id, input)
    const selected = () => selectedImageIds.value.length === 1 && selectedImageId.value === input.imageId
    if (!input.cropType || !input.imageId || !selected()) return false
    const closed = await sendCrop(state, SHEET_IMAGE_CROP_OPERATIONS.close, { ...input, cropType: undefined, isAuto: true, isCancel: false })
    if (!closed) return false
    await nextTick()
    if (operation !== cropOperation || !state.host.sameTarget() || generation !== state.generation || state.userId !== context.userId()
      || input.signal?.aborted || !selected() || pending.value || editor.value || saving.value) return false
    // Closing an unchanged window produces no revision. A committed window can advance by exactly one.
    const next = capture({ ...input, expectedRevision: undefined, isAuto: undefined }), before = input.expectedRevision, after = next.input.expectedRevision
    if (next.input.expectedHistoryGeneration !== input.expectedHistoryGeneration || after !== before && (before === undefined || after !== before + 1)) return false
    if (state.host.studio && before === after && state.model !== next.model) return false
    return sendCrop(next, id, next.input)
  }
  async function runImageCommand(commandId: string, params?: unknown): Promise<boolean> {
    if (!context.active() || !finishEdit()) return false
    try {
      const id = commandId as SheetImageCommandId, readOnly = id === SHEET_IMAGE_COMMANDS.saveCell || id === SHEET_IMAGE_COMMANDS.save
      const state = capture(params, readOnly)
      if (id === SHEET_IMAGE_COMMANDS.insertCell && state.host.view.sheets.find(sheet => sheet.id === state.input.sheetId)?.chartSheet) return false
      let input = state.input
      if (sheetImageAlignTypeForOperation(id, input.alignType) !== undefined && input.imageIds === undefined && input.drawingIds === undefined && input.drawings === undefined)
        input = { ...input, imageIds: [...selectedImageIds.value] }
      if (id === SHEET_IMAGE_COMMANDS.edit) { if (!input.imageId || editor.value) return false; openImageEditor(input.imageId, input.row, input.column, input); return Boolean(editor.value) }
      if (readOnly) return await runSave(state, id, input)
      const standalone = !state.host.studio || !state.input.unitId
      if ((Object.values(SHEET_IMAGE_CROP_OPERATIONS) as readonly string[]).includes(id)) {
        return await runCrop(state, id as SheetImageCropOperation, input)
      }
      if (standalone && input.files !== undefined) {
        if (!input.files?.length) return false
        input = { ...input, resources: await prepareSheetImageFiles(input.files, { signal: input.signal, current: () => { assertCurrent(state); return true } }) }
      } else if (standalone && input.source !== undefined) input = { ...input, resources: [await prepareSheetImageUrl(input.source, { signal: input.signal, name: input.name })] }
      else if (standalone && input.resources !== undefined) input = { ...input, resources: await prepareSheetImageResources(input.resources, { signal: input.signal, current: () => { assertCurrent(state); return true } }) }
      else if (standalone && input.images !== undefined) {
        const resources = await prepareSheetImageResources(input.images.map(image => image.resource), { signal: input.signal, current: () => { assertCurrent(state); return true } })
        input = { ...input, images: input.images.map((image, index) => ({ ...image, resource: resources[index]! })) }
      }
      if ([SHEET_IMAGE_COMMANDS.insertFloat, SHEET_IMAGE_COMMANDS.insertCell, SHEET_IMAGE_COMMANDS.addBackground].some(item => item === id)
        && input.resources === undefined && input.images === undefined && input.files === undefined && input.source === undefined && standalone) {
        const resources = await requestPicker(id, input)
        if (!resources) return false
        input = { ...input, resources }
      }
      const changed = await runCaptured(state, id, input)
      if (changed && id === SHEET_IMAGE_COMMANDS.remove) {
        const removed = new Set(input.imageIds ?? (input.imageId ? [input.imageId] : [])); selectedImageIds.value = selectedImageIds.value.filter(id => !removed.has(id))
      }
      return changed
    } catch (reason: unknown) { context.notify(reason instanceof Error ? reason.message : '图片操作失败。'); return false }
  }
  function openImageEditor(imageId: string, row?: number, column?: number, input?: SheetImageCommandInput): void {
    if (!context.active() || !finishEdit() || pending.value || editor.value || saving.value) return
    try {
      const state = capture({ ...input, row, column }), sheet = state.host.view.sheets.find(item => item.id === state.input.sheetId)!
      let image: SheetCellImage | SheetFloatingImage | undefined = sheet.images?.find(item => item.id === imageId)
      if (!image) {
        const entries = Object.entries(sheet.cells).filter(([, cell]) => cell.image?.id === imageId)
        const entry = row !== undefined && column !== undefined ? entries.find(([key]) => key === cellKey(row, column)) : entries.length === 1 ? entries[0] : undefined
        if (!entry && entries.length > 1) throw new Error('图片身份重复，请从目标单元格打开属性。')
        const point = entry && parseCellKey(entry[0])
        image = entry?.[1].image ?? undefined
        if (point) { state.input.row = point.row; state.input.column = point.col }
      }
      if (!image) throw new Error('找不到目标图片。')
      if ('anchor' in image) { state.input.row = image.anchor.row; state.input.column = image.anchor.column }
      assertSelectionPermission(state)
      const workbook = state.host.studio && state.input.unitId ? state.host.studio.getWorkbookModel(state.input.unitId) : applyExcelWorkbookView(createBlankWorkbook(), state.host.view)
      const sourceSheet = workbook?.sheets.find(sheet => sheet.id === state.input.sheetId)
      const axes = workbook && sourceSheet ? sheetClipboardObjectAxes(workbook, sourceSheet) : undefined
      if ('anchor' in image && workbook && sourceSheet && !canViewProtectedRanges(sourceSheet, [sheetClipboardObjectRange(workbook, sourceSheet.id, sheetImageClipboardBounds(workbook, sourceSheet, image))], state.userId)) throw new Error('没有读取目标图片范围的权限。')
      const anchorIds = state.input.imageIds && state.input.imageIds.length > 1 ? state.input.imageIds : undefined
      if (anchorIds) {
        if (!anchorIds.includes(imageId) || !workbook || !sourceSheet || !axes || !('anchor' in image)) throw new Error('图片选区已更改。')
        const targets = sheetImageAnchorTargets(sourceSheet.images ?? [], anchorIds)
        const ranges = targets.map(target => sheetClipboardObjectRange(workbook, sourceSheet.id, sheetImageClipboardBounds(workbook, sourceSheet, target)))
        if (!canViewProtectedRanges(sourceSheet, ranges, state.userId) || !canEditProtectedRanges(sourceSheet, ranges, state.userId)) throw new Error('没有操作选区全部图片的权限。')
        image = targets[0]!
      }
      dialogGeneration++; closeCurrent = undefined
      const request: SheetImageEditorRequest = { anchorIds, image: cloneModel(image), axes, row: 'anchor' in image ? undefined : state.input.row, column: 'anchor' in image ? undefined : state.input.column }
      if ('anchor' in image) {
        request.arrange = async type => { await commitImageProperty(request, { arrangeType: type }) }
        if (axes) request.commitProperty = changes => commitImageProperty(request, changes)
      }
      editor.value = { ...state, request }
      imageError.value = ''; busy.value = false
    } catch (reason: unknown) { context.notify(reason instanceof Error ? reason.message : '无法打开图片属性。') }
  }
  async function commitImageProperty(request: SheetImageEditorRequest, changes: SheetImagePanelSelectionChanges | { arrangeType: 0 | 1 | 2 | 3 }): Promise<SheetFloatingImage | undefined> {
    const state = editor.value
    if (!state || busy.value || state.request !== request || !('anchor' in request.image)) return
    const controller = new AbortController(), ids = request.anchorIds ?? [request.image.id], preview = opacity.value
    state.controller = controller; busy.value = true; imageError.value = ''
    try {
      assertCurrent(state)
      const previous = state.host.view.sheets.find(sheet => sheet.id === state.host.sheetId)?.images ?? []
      const targets = sheetImageAnchorTargets(previous, ids)
      let expected = targets, changed: boolean
      const params = { ...state.input, imageIds: ids, drawingIds: undefined, imageId: undefined, drawings: undefined, signal: controller.signal }
      if ('arrangeType' in changes) {
        changed = await runCaptured(state, SHEET_IMAGE_COMMANDS.arrange, { ...params, drawingIds: ids, arrangeType: changes.arrangeType, zOrder: undefined })
      } else {
        if (!request.axes) throw new Error('图片位置更新需要目标工作表的尺寸索引。')
        const plan = sheetImagePanelChanges(previous, ids, request.axes, changes)
        if (!plan.changed.length) return cloneModel(targets[0]!)
        const replacements = new Map(plan.changed.map(image => [image.id, image]))
        expected = targets.map(image => replacements.get(image.id) ?? image)
        changed = plan.alignType
          ? await runCaptured(state, SHEET_IMAGE_ALIGN_OPERATIONS.align, { ...params, alignType: plan.alignType })
          : await runCaptured(state, SHEET_IMAGE_COMMANDS.updateBatch, { ...params, images: plan.changed }, plan.placements)
        if (!changed) throw new Error('图片属性修改未生效。')
      }
      if (editor.value !== state || controller.signal.aborted || !changed) return
      await nextTick()
      if (editor.value !== state || controller.signal.aborted) return
      const before = state.input.expectedRevision, studio = state.host.studio
      if (!state.host.sameTarget() || generation !== state.generation || context.userId() !== state.userId
        || state.input.signal?.aborted || studio && state.input.unitId && studio.getWorkbookRevision(state.input.unitId) !== before! + 1) {
        cancelEditor(); return
      }
      const refreshed = capture({ ...state.input, expectedRevision: undefined })
      const images = refreshed.host.view.sheets.find(sheet => sheet.id === state.host.sheetId)?.images ?? []
      const committed = sheetImageAnchorTargets(images, ids)
      if (refreshed.input.expectedHistoryGeneration !== state.input.expectedHistoryGeneration
        || !equivalentModelData(committed, expected)) {
        cancelEditor(); return
      }
      // Keep the dialog owner stable. Rebase only after the exact ordered
      // selection and the history generation match this command's receipt.
      Object.assign(state, refreshed)
      request.image = cloneModel(committed[0]!)
      if (preview?.drawingId === request.image.id && 'arrangeType' in changes) {
        opacity.value = { ...preview, current: () => editor.value === state && currentVersion(state) }
      }
      return cloneModel(committed[0]!)
    } catch (reason) {
      if (editor.value === state && !controller.signal.aborted) imageError.value = reason instanceof Error ? reason.message : '无法更新图片属性。'
    } finally {
      if (editor.value === state && !('arrangeType' in changes)) opacity.value = undefined
      if (editor.value === state) { state.controller = undefined; busy.value = false }
    }
  }
  async function confirmEditor(patch: SheetImageCommandInput['patch'], replaceFiles: readonly File[] = [], alignType?: SheetImageAlignType): Promise<void> {
    const state = editor.value
    if (!state || busy.value) return
    const controller = new AbortController(); state.controller = controller; busy.value = true; imageError.value = ''
    try {
      assertCurrent(state)
      const { anchorIds, axes } = state.request
      if (anchorIds) {
        if (replaceFiles.length || !axes) throw new Error('图片多选不支持替换文件。')
        const images = state.host.view.sheets.find(sheet => sheet.id === state.host.sheetId)?.images ?? []
        const plan = sheetImagePanelSelectionChanges(images, anchorIds, axes, { anchorType: patch?.anchorType, opacity: patch?.opacity, alignType })
        if (plan.changed.length) {
          const params = { ...state.input, signal: controller.signal, imageIds: anchorIds, drawingIds: undefined, drawings: undefined }
          const committed = plan.alignType
            ? await runCaptured(state, SHEET_IMAGE_ALIGN_OPERATIONS.align, { ...params, alignType: plan.alignType })
            : await runCaptured(state, SHEET_IMAGE_COMMANDS.updateBatch, { ...params, images: plan.changed }, plan.placements)
          if (!committed) throw new Error('未能应用选区图片属性。')
        }
        if (editor.value === state) { editor.value = undefined; closeCurrent ??= publishedImageCurrent(state) }
        return
      }
      if (replaceFiles.length > 1) throw new Error('替换图片一次只能选择一个文件。')
      const replacement = replaceFiles.length ? (await prepareSheetImageFiles(replaceFiles, { signal: controller.signal,
        current: () => { assertCurrent(state); return true } }))[0] : undefined
      assertCurrent(state)
      const changed = await runCaptured(state, SHEET_IMAGE_COMMANDS.update, { ...state.input, signal: controller.signal, imageId: state.request.image.id,
        patch: { ...patch, ...(replacement ? { resource: replacement } : {}) } })
      if (editor.value !== state) return
      if (!changed && (replacement || Object.entries(patch ?? {}).some(([key, value]) =>
        !equivalentModelData(Reflect.get(state.request.image, key), value)))) throw new Error('图片修改未生效，请重试。')
      if (editor.value === state) { editor.value = undefined; closeCurrent ??= publishedImageCurrent(state) }
    } catch (reason: unknown) { if (editor.value === state && !controller.signal.aborted) imageError.value = reason instanceof Error ? reason.message : '无法修改图片。' }
    finally {
      if (editor.value === state) opacity.value = undefined
      if (editor.value === state || !editor.value) busy.value = false
    }
  }
  async function requestSaver(request: SheetImageSaveRequest, input: SheetImageCommandInput, save: SheetImageSaveAction): Promise<boolean> {
    if (!context.active() || !finishEdit() || pending.value || editor.value || saving.value) return false
    const state = capture(input, true); imageError.value = ''; progress.value = ''; busy.value = false
    dialogGeneration++; closeCurrent = undefined
    return new Promise(resolve => {
      const cancel = () => { if (saving.value === task) cancelSave() }
      const task: PendingImageSave = { ...state, request: cloneModel(request), save,
        resolve: value => { input.signal?.removeEventListener('abort', cancel); resolve(value) } }
      saving.value = task; input.signal?.addEventListener('abort', cancel, { once: true }); if (input.signal?.aborted) cancel()
    })
  }
  async function confirmSave(config: SheetImageSaveConfig): Promise<void> {
    const state = saving.value
    if (!state || busy.value) return
    const controller = new AbortController(); state.controller = controller; busy.value = true; imageError.value = ''
    try {
      assertCurrent(state)
      const saved = await state.save(validateSheetImageSaveConfig(config), controller.signal)
      assertCurrent(state)
      if (saving.value === state && saved) { saving.value = undefined; closeCurrent = publishedImageCurrent(state); state.resolve(true) }
    } catch (reason: unknown) { if (saving.value === state && !controller.signal.aborted) imageError.value = reason instanceof Error ? reason.message : '无法保存图片。' }
    finally { if (saving.value === state || !saving.value) busy.value = false }
  }
  async function runSave(state: CapturedImageHost, id: SheetImageCommandId, input: SheetImageCommandInput): Promise<boolean> {
    const { studio, view } = state.host
    if (studio && view.id) return studio.executeCommand(id, { ...input, ranges: input.ranges ?? context.ranges(), showSaveDialog: input.showSaveDialog ?? true })
    const model = applyExcelWorkbookView(createBlankWorkbook(), view), sheet = model.sheets.find(item => item.id === context.sheetId())!
    const floating = id === SHEET_IMAGE_COMMANDS.save && sheet.images?.find(image => image.id === input.imageId)
    const ranges = floating ? [sheetClipboardObjectRange(model, sheet.id, sheetImageClipboardBounds(model, sheet, floating))] : input.ranges ?? context.ranges()
    const entries = floating ? [{ row: floating.anchor.row, column: floating.anchor.column, cellAddress: formatProtectionRange(ranges[0]!), image: floating }] : collectSheetCellImages(sheet, ranges)
    if (!entries.length) return false
    if (!canViewProtectedRanges(sheet, floating ? ranges : entries.map(entry => ({ startRow: entry.row, endRow: entry.row, startCol: entry.column, endCol: entry.column })), state.userId)) throw new Error('没有保存目标图片范围的权限。')
    const request = createSheetImageSaveRequest(sheet, ranges, entries, (row, column) => canViewProtectedRanges(sheet,
      [{ startRow: row, endRow: row, startCol: column, endCol: column }], state.userId))
    const save = (config: SheetImageSaveConfig, signal?: AbortSignal) => saveSheetImageFiles(request, config, { single: entries.length === 1, signal,
      assertCurrent: () => { assertCurrent(state); if (!canViewProtectedRanges(sheet, [...(floating ? ranges : []), ...sheetImageSaveReadRanges(request, config)], state.userId)) throw new Error('没有保存图片或读取文件名列的权限。') } })
    return entries.length > 1 && input.showSaveDialog !== false ? requestSaver(request, input, save) : save(input.saveConfig ?? sheetImageSaveConfig(), input.signal)
  }
  function saveImage(imageId: string): void {
    void runImageCommand(SHEET_IMAGE_COMMANDS.save, { imageId })
  }
  watch([() => context.studio(), () => context.workbook().id], ([studio, unitId], _previous, onCleanup) => {
    if (!studio || !unitId || studio.isDisposed || !studio.getWorkbookModel(unitId)) return
    const owner = bindSheetImagePicker(studio, unitId, requestPicker)
    const saver = bindSheetImageSaver(studio, unitId, requestSaver)
    const imageEditor = bindSheetImageEditor(studio, unitId, input => { if (!input.imageId || editor.value) return false; openImageEditor(input.imageId, input.row, input.column, input); return Boolean(editor.value) })
    const preview = bindSheetImageOpacityPreview(studio, unitId, externalPreview)
    let pendingClose: CapturedImageHost | undefined, cropRequest = 0
    const cropper = bindSheetImageCropper(studio, unitId, (id, input) => {
      const closed = pendingClose, request = ++cropRequest
      pendingClose = undefined
      if (!context.active() || pending.value || editor.value || saving.value || !finishEdit()) return { handled: false }
      const state = capture(input); assertCurrent(state)
      if (id === SHEET_IMAGE_CROP_OPERATIONS.close) {
        const result = context.crop?.(id, state.input) ?? { handled: false }
        if (input.isAuto && result.handled && result.image && request === cropRequest) {
          pendingClose = state
          void nextTick(() => { if (pendingClose === state) pendingClose = undefined })
        }
        return result
      }
      // A synchronous preset switch commits the old crop before Vue publishes
      // the new sheet to Canvas. Only resume this exact close on its own revision.
      if (closed && closed.input.expectedRevision !== undefined && state.input.expectedRevision === closed.input.expectedRevision + 1
        && closed.input.imageId === input.imageId && closed.host.sheetId === state.host.sheetId && closed.generation === generation
        && closed.input.expectedHistoryGeneration === state.input.expectedHistoryGeneration && closed.userId === state.userId) {
        void nextTick(() => {
          if (request !== cropRequest || !currentVersion(state) || pending.value || editor.value || saving.value || cropReader.read()
            || selectedImageIds.value.length !== 1 || selectedImageId.value !== state.input.imageId
            || studio.getCommandDisabledReasons(id, unitId).length) return
          context.crop?.(id, state.input)
        })
        return { handled: true }
      }
      return context.crop?.(id, state.input) ?? { handled: false }
    }, () => {
      if (!context.active() || pending.value || editor.value || saving.value || studio.isDisposed || studio !== context.studio()
        || unitId !== context.workbook().id || !studio.getWorkbookModel(unitId) || studio.currentUserId !== context.userId()) return undefined
      const session = cropReader.read()
      if (session && context.sheetId() === session.sheetId && selectedImageIds.value.length === 1 && selectedImageId.value === session.imageId) return session
      return undefined
    })
    const selection = bindSheetImageSelection(studio, unitId, () => ({ sheetId: context.sheetId(), imageIds: context.active() ? selectedImageIds.value : [] }))
    onCleanup(() => { owner.dispose(); saver.dispose(); imageEditor.dispose(); preview.dispose(); cropper.dispose(); selection.dispose(); cancelPicker(); cancelEditor(); cancelSave() })
  }, { immediate: true, flush: 'sync' })
  watch([() => context.studio(), () => context.active(), () => context.workbook().id, () => context.sheetId(), () => context.userId(), () => {
    const studio = context.studio(), unitId = context.workbook().id
    return studio && unitId && !studio.isDisposed && studio.getWorkbookModel(unitId) ? studio.editor.history.captureSavepoint(unitId).generation : undefined
  }], () => {
    generation++; opacity.value = undefined; selectedImageId.value = undefined; cancelPicker(); cancelEditor(); cancelSave()
  }, { flush: 'sync' })
  onScopeDispose(() => { generation++; cancelPicker(); cancelEditor(); cancelSave() })
  watch(() => context.workbook().sheets.find(sheet => sheet.id === context.sheetId())?.images?.map(image => image.id).join('\u0000'), () => {
    const ids = new Set(context.workbook().sheets.find(sheet => sheet.id === context.sheetId())?.images?.map(image => image.id) ?? [])
    selectedImageIds.value = selectedImageIds.value.filter(id => ids.has(id))
  })
  return { pending, editor, saving, pickerRequest, editorRequest, saveRequest, selectedImageId, selectedImageIds, imageError, busy, progress,
    runImageCommand, confirmPicker, cancelPicker, openImageEditor, confirmEditor, cancelEditor, confirmSave, cancelSave, afterClose, saveImage }
}
