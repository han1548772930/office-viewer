import { computed, nextTick, onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { ExcelWorkbookView } from '../../services/excelViewAdapter.ts'
import { applyExcelWorkbookView, toExcelWorkbookView } from '../../services/excelViewAdapter.ts'
import { createBlankWorkbook } from '../../domain/model.ts'
import type { SheetDrawingRef, SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import type { SheetShapePlacement } from '../../domain/sheet-shapes.ts'
import { bindSheetShapeEditor, type SheetShapeUiRequest } from '../../api/sheet-shape-editors.ts'
import { SHEET_SHAPE_COMMANDS, sheetShapeCommandInput, type SheetShapeCommandInput } from '../../api/sheet-shape-commands.ts'
import { sheetClipboardObjectAxes } from '../../features/sheet-workbench/sheet-clipboard-object-geometry.ts'
import { sheetShapeDrawingGeometry, sheetShapePlacementFromGeometry } from '../../features/sheet-shapes/sheet-shape-placement.ts'
import { changeSheetShapeType, createSheetShape, flipSheetShape, mergeSheetShapeData, patchSheetShape, rotateSheetShape, type SheetShapePatch } from '../../features/sheet-shapes/sheet-shape-authoring.ts'
import { applySheetShapeQuickStyle } from '../../features/sheet-shapes/sheet-shape-quick-styles.ts'
import { editSheetShapeText, patchSheetShapeText } from '../../features/sheet-shapes/sheet-shape-text-edit.ts'
import { reconcileSheetDrawingState, sheetDrawingRefAffectedRanges } from '../../features/sheet-drawings/sheet-drawing-host.ts'
import { canEditProtectedRanges, canEditWorksheetProtection, canViewProtectedRanges, canViewWorksheetProtection } from '../../features/sheet-protection/range-protection.ts'
import { prepareSheetImageFiles } from '../../features/sheet-images/sheet-image-io.ts'
import { applySheetSmartArtOperation, layoutSheetSmartArt, type SheetSmartArtOperation } from '../../features/sheet-shapes/sheet-smart-art.ts'
import { sheetSmartArtPresentationShapes } from '../../features/sheet-shapes/sheet-smart-art-presentation.ts'

interface Context {
  studio(): OfficeStudio | undefined; workbook(): ExcelWorkbookView; sheetId(): string; userId(): string; active(): boolean
  selected(): readonly SheetDrawingRef[]; select(refs: readonly SheetDrawingRef[]): void; finishEdit(): boolean
  applyView(view: ExcelWorkbookView): void; changed(): void; focus(): void
}
export function useSheetShapes(context: Context) {
  const panelOpen = ref(false), objectListOpen = ref(false), smartArtOpen = ref(false), textOpen = ref(false), textDraft = ref(''), toolbarVisible = ref(true), targetId = ref(''), error = ref(''), busy = ref(false),
    textOwner = shallowRef<{ unitId: string; sheetId: string; shapeId: string; revision?: number; generation?: number; userId: string; signature: string }>()
  const smartArtOwner = shallowRef<NonNullable<typeof textOwner.value>>()
  let controller: AbortController | undefined
  const model = () => context.studio()?.getWorkbookModel(context.workbook().id) ?? applyExcelWorkbookView(createBlankWorkbook(context.workbook().name), context.workbook()),
    shape = computed(() => { const sheet = context.workbook().sheets.find(sheet => sheet.id === context.sheetId()); return sheet?.shapes?.find(shape => shape.id === targetId.value) }),
    selectedShape = computed(() => context.selected().length === 1 && context.selected()[0]?.kind === 'shape' ? context.workbook().sheets.find(sheet => sheet.id === context.sheetId())?.shapes?.find(shape => shape.id === context.selected()[0]!.id) : undefined),
    shapes = computed(() => context.workbook().sheets.find(sheet => sheet.id === context.sheetId())?.shapes ?? []),
    modalOpen = computed(() => textOpen.value || smartArtOpen.value || busy.value), editable = computed(() => { const current = model(), sheet = current.sheets.find(sheet => sheet.id === context.sheetId()); return !!sheet && context.active() && canViewWorksheetProtection(sheet, context.userId()) && canEditWorksheetProtection(sheet, context.userId()) })
  function currentInput(input: SheetShapeCommandInput = {}): SheetShapeCommandInput {
    const api = context.studio(), unitId = context.workbook().id
    return { ...input, ...(unitId ? { unitId } : {}), sheetId: context.sheetId(), shapeId: input.shapeId ?? (targetId.value || selectedShape.value?.id),
      ...(api && unitId ? { expectedRevision: input.expectedRevision ?? api.getWorkbookRevision(unitId), expectedHistoryGeneration: input.expectedHistoryGeneration ?? api.editor.history.captureSavepoint(unitId).generation, host: input.host ?? { unitId, sheetId: context.sheetId() } } : {}) }
  }
  function run(id: string, value: unknown = {}): boolean {
    if (!context.active() || !context.finishEdit()) return false
    try {
      const supplied = sheetShapeCommandInput(value), api = context.studio(), unitId = context.workbook().id, input = currentInput(supplied), signature = JSON.stringify(context.workbook()), sheetId = context.sheetId(), userId = context.userId()
      if (supplied.unitId !== undefined && supplied.unitId !== unitId || supplied.sheetId !== undefined && supplied.sheetId !== sheetId || supplied.subUnitId !== undefined && supplied.subUnitId !== sheetId) throw new Error('形状命令宿主已切换。')
      const operation = [SHEET_SHAPE_COMMANDS.objects, SHEET_SHAPE_COMMANDS.format, SHEET_SHAPE_COMMANDS.closeFormat, SHEET_SHAPE_COMMANDS.editText, SHEET_SHAPE_COMMANDS.floating].some(command => command === id)
      if (operation) {
        if (api && unitId) return api.executeCommandSync(id, input) === true
        if (id === SHEET_SHAPE_COMMANDS.objects) objectListOpen.value = supplied.value !== 'close'
        else if (id === SHEET_SHAPE_COMMANDS.format) { targetId.value = input.shapeId ?? ''; panelOpen.value = true }
        else if (id === SHEET_SHAPE_COMMANDS.closeFormat) panelOpen.value = false
        else if (id === SHEET_SHAPE_COMMANDS.floating) toolbarVisible.value = !toolbarVisible.value
        else openText(input.shapeId)
        return true
      }
      let changed = false
      if (api && unitId) {
        changed = api.executeCommandSync(id, input) === true
        if (changed && context.active() && context.workbook().id === unitId && context.sheetId() === sheetId && context.userId() === userId && !api.isDisposed) {
          const next = api.getWorkbookModel(unitId); if (next) context.applyView(toExcelWorkbookView(next))
        }
      } else {
        const current = model(), sheet = current.sheets.find(sheet => sheet.id === sheetId)
        if (!sheet || !editable.value) return false
        const axes = sheetClipboardObjectAxes(current, sheet), before = structuredClone(current), isInsert = id === SHEET_SHAPE_COMMANDS.insert || id === SHEET_SHAPE_COMMANDS.menuInsert
        let ids: string[] = []
        if (isInsert) { const added = createSheetShape(sheetId, input.create ?? { preset: input.shapeType ?? input.value ?? 'rect' }, sheet.shapes); sheet.shapes = [...sheet.shapes ?? [], added]; ids = [added.id] }
        else {
          const shapeId = input.shapeId, existing = sheet.shapes?.find(shape => shape.id === shapeId)
          if (!existing) return false
          let next: SheetDrawingShapeDTO = existing
          if (id === SHEET_SHAPE_COMMANDS.convertSmartArt) {
            if (!existing.shapeData?.smartArt) return false
            const added = sheetSmartArtPresentationShapes(existing, input.conversionIds ?? existing.shapeData.smartArt.presentationOrder.map(() => crypto.randomUUID())), candidateIds = new Set(sheet.shapes!.map(shape => shape.id))
            if (added.some(shape => candidateIds.has(shape.id))) throw new Error('转换后的形状ID冲突。')
            sheet.shapes = sheet.shapes!.flatMap(shape => shape.id === existing.id ? added : [shape]); ids = added.map(shape => shape.id)
          } else if (input.smartArtOperations) {
            let smartArt = existing.shapeData?.smartArt; if (!smartArt) return false
            for (const operation of input.smartArtOperations) smartArt = applySheetSmartArtOperation(smartArt, operation)
            if (smartArt.structureDirty) smartArt = layoutSheetSmartArt(smartArt)
            next = patchSheetShape(existing, { shapeData: { ...existing.shapeData!, smartArt } }, axes)
          } else if (input.patch) next = patchSheetShape(existing, input.patch, axes)
          else if (id === SHEET_SHAPE_COMMANDS.changeType) next = changeSheetShapeType(existing, input.shapeType ?? input.value ?? '')
          else if (id === SHEET_SHAPE_COMMANDS.quickStyle) next = patchSheetShape(existing, { shapeData: applySheetShapeQuickStyle(existing.shapeData, input.presetId ?? input.value ?? '', existing.shapeData?.connector || existing.source.kind === 'preset' && /(?:^line|Connector)/.test(existing.source.preset) ? 'line' : 'shape') }, axes)
          else if (input.shapeData) next = patchSheetShape(existing, { shapeData: mergeSheetShapeData(existing.shapeData, input.shapeData) }, axes)
          else if (id === SHEET_SHAPE_COMMANDS.rotate) next = rotateSheetShape(existing, input.angle ?? input.rotation ?? 0, axes)
          else if (id === SHEET_SHAPE_COMMANDS.flip) next = flipSheetShape(existing, !!input.flipH, !!input.flipV, axes)
          else if (id === SHEET_SHAPE_COMMANDS.text && (input.text || input.textPatch)) next = patchSheetShape(existing, { shapeData: { ...existing.shapeData ?? { version: 1 }, text: input.text ?? patchSheetShapeText(existing.shapeData?.text ?? { text: '' }, input.textPatch!, userId) } }, axes)
          else throw new Error('形状命令缺少更新数据。')
          if (id !== SHEET_SHAPE_COMMANDS.convertSmartArt) { sheet.shapes = sheet.shapes!.map(shape => shape.id === shapeId ? next : shape); ids = [existing.id] }
        }
        reconcileSheetDrawingState(current, sheetId)
        const refs = ids.map(id => ({ kind: 'shape' as const, id })), ranges = [...sheetDrawingRefAffectedRanges(before, sheetId, refs), ...sheetDrawingRefAffectedRanges(current, sheetId, refs)]
        if (!canViewProtectedRanges(sheet, ranges, userId) || !canEditProtectedRanges(sheet, ranges, userId)) throw new Error('没有编辑形状完整范围的权限。')
        if (JSON.stringify(context.workbook()) !== signature || context.userId() !== userId || context.sheetId() !== sheetId) throw new Error('形状编辑目标已更改。')
        changed = JSON.stringify(before) !== JSON.stringify(current); if (changed) { const view = toExcelWorkbookView(current); if (!unitId) delete view.id; context.applyView(view); context.select(refs) }
      }
      if (changed) context.changed()
      error.value = ''; return changed
    } catch (reason) { error.value = reason instanceof Error ? reason.message : '形状编辑失败。'; return false }
  }
  function open(request: SheetShapeUiRequest): boolean {
    if (!context.active() || request.unitId !== context.workbook().id || request.sheetId !== context.sheetId() || !context.finishEdit()) return false
    if (request.shapeId) targetId.value = request.shapeId
    if (request.kind === 'objects') objectListOpen.value = !request.close
    else if (request.kind === 'format') panelOpen.value = !request.close
    else if (request.kind === 'toggle-toolbar') toolbarVisible.value = !toolbarVisible.value
    else if (request.kind === 'text') openText(request.shapeId)
    return true
  }
  function openText(id = selectedShape.value?.id ?? targetId.value): void {
    const workbook = model(), current = workbook.sheets.find(sheet => sheet.id === context.sheetId())?.shapes?.find(shape => shape.id === id), api = context.studio(), unitId = context.workbook().id
    if (!current || current.shapeData?.connector || current.shapeData?.formulaBinding || !editable.value) return
    if (current.shapeData?.smartArt) { openSmartArt(current.id); return }
    targetId.value = current.id; textDraft.value = current.shapeData?.text?.text ?? ''; textOpen.value = true
    textOwner.value = { unitId: unitId ?? '', sheetId: context.sheetId(), shapeId: current.id, revision: api && unitId ? api.getWorkbookRevision(unitId) : undefined, generation: api && unitId ? api.editor.history.captureSavepoint(unitId).generation : undefined, userId: context.userId(), signature: JSON.stringify(current) }
  }
  function captureSmartArtOwner() {
    const current = shape.value, api = context.studio(), unitId = context.workbook().id
    if (!current?.shapeData?.smartArt) return undefined
    return { unitId: unitId ?? '', sheetId: context.sheetId(), shapeId: current.id, revision: api && unitId ? api.getWorkbookRevision(unitId) : undefined, generation: api && unitId ? api.editor.history.captureSavepoint(unitId).generation : undefined, userId: context.userId(), signature: JSON.stringify(current) }
  }
  function openSmartArt(id = selectedShape.value?.id ?? targetId.value): void {
    if (!editable.value || !context.active() || !context.finishEdit() || !id) return
    targetId.value = id; const owner = captureSmartArtOwner(); if (!owner) return
    smartArtOwner.value = owner; smartArtOpen.value = true; error.value = ''
  }
  const smartArtCurrent = computed(() => { const owner = smartArtOwner.value, current = shape.value, api = context.studio(); return !!owner && owner.userId === context.userId() && owner.sheetId === context.sheetId() && owner.unitId === (context.workbook().id ?? '') && current?.id === owner.shapeId && JSON.stringify(current) === owner.signature && (!api || !owner.unitId || api.getWorkbookRevision(owner.unitId) === owner.revision && api.editor.history.captureSavepoint(owner.unitId).generation === owner.generation) })
  function smartArtOperation(operation: SheetSmartArtOperation): boolean {
    const owner = smartArtOwner.value; if (!owner || !smartArtCurrent.value) { error.value = 'SmartArt或宿主已变化，请重新打开。'; return false }
    const changed = run(SHEET_SHAPE_COMMANDS.smartArt, { shapeId: owner.shapeId, smartArtOperations: [operation], ...(owner.revision === undefined ? {} : { expectedRevision: owner.revision, expectedHistoryGeneration: owner.generation }) })
    if (changed) smartArtOwner.value = captureSmartArtOwner()
    return changed
  }
  function convertSmartArt(): void { const owner = smartArtOwner.value; if (!owner || !smartArtCurrent.value) return; if (run(SHEET_SHAPE_COMMANDS.convertSmartArt, { shapeId: owner.shapeId, ...(owner.revision === undefined ? {} : { expectedRevision: owner.revision, expectedHistoryGeneration: owner.generation }) })) { smartArtOpen.value = false; smartArtOwner.value = undefined } }
  function confirmText(): void {
    const owner = textOwner.value, api = context.studio(), current = shape.value
    if (!owner || !current) return
    try {
      if (owner.userId !== context.userId() || owner.sheetId !== context.sheetId() || owner.unitId !== (context.workbook().id ?? '') || JSON.stringify(current) !== owner.signature || api && owner.unitId && (api.getWorkbookRevision(owner.unitId) !== owner.revision || api.editor.history.captureSavepoint(owner.unitId).generation !== owner.generation)) throw new Error('形状文字或宿主已更改，请重新打开编辑。')
      const text = editSheetShapeText(current.shapeData?.text ?? { text: '' }, textDraft.value, context.userId())
      if (run(SHEET_SHAPE_COMMANDS.text, { shapeId: current.id, text })) { textOpen.value = false; textOwner.value = undefined }
    } catch (reason) { error.value = reason instanceof Error ? reason.message : '形状文字提交失败。' }
  }
  function placement(kind: SheetShapePlacement['kind']): void { const current = shape.value, workbook = model(), sheet = workbook.sheets.find(sheet => sheet.id === context.sheetId()); if (current && sheet) { const axes = sheetClipboardObjectAxes(workbook, sheet); patch({ placement: sheetShapePlacementFromGeometry(sheetShapeDrawingGeometry(current, axes), kind, axes) }) } }
  function patch(value: SheetShapePatch): boolean { return run(SHEET_SHAPE_COMMANDS.update, { shapeId: targetId.value || selectedShape.value?.id, patch: value }) }
  async function picture(files: readonly File[]): Promise<void> {
    const current = shape.value
    if (!current || files.length !== 1) return
    controller?.abort(); const task = controller = new AbortController(), signature = JSON.stringify(current), sheetId = context.sheetId(), userId = context.userId(); busy.value = true
    try { const resources = await prepareSheetImageFiles(files, { signal: task.signal }); if (controller !== task || task.signal.aborted || sheetId !== context.sheetId() || userId !== context.userId() || signature !== JSON.stringify(shape.value)) return
      patch({ shapeData: { ...current.shapeData ?? { version: 1 }, fill: { kind: 'picture', picture: { resource: resources[0]!, mode: 'stretch' } } } })
    } catch (reason) { if (!task.signal.aborted) error.value = reason instanceof Error ? reason.message : '无法读取形状图片。' }
    finally { if (controller === task) { controller = undefined; busy.value = false } }
  }
  const closeText = () => { textOpen.value = false; textOwner.value = undefined }
  const afterClose = () => void nextTick(() => { if (context.active() && !modalOpen.value) context.focus() })
  watch(selectedShape, value => { if (smartArtOpen.value && value?.id !== smartArtOwner.value?.shapeId) { smartArtOpen.value = false; smartArtOwner.value = undefined }; if (value) targetId.value = value.id })
  watch([context.studio, () => context.workbook().id], ([api, unitId], _previous, cleanup) => { if (api && unitId) { const owner = bindSheetShapeEditor(api, unitId, open); cleanup(() => owner.dispose()) } }, { immediate: true })
  watch([context.active, () => context.workbook().id, context.sheetId, context.userId], () => { controller?.abort(); busy.value = false; panelOpen.value = objectListOpen.value = smartArtOpen.value = false; smartArtOwner.value = undefined; closeText(); targetId.value = ''; error.value = '' }, { flush: 'sync' })
  onScopeDispose(() => controller?.abort())
  return { panelOpen, objectListOpen, smartArtOpen, smartArtCurrent, textOpen, textDraft, toolbarVisible, selectedShape, targetId, shape, shapes, modalOpen, editable, error, busy,
    run, patch, picture, placement, openText, confirmText, closeText, openSmartArt, smartArtOperation, convertSmartArt, afterClose }
}
