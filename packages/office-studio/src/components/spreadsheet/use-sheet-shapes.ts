import { computed, nextTick, onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { ExcelWorkbookView } from '../../services/excelViewAdapter.ts'
import { applyExcelWorkbookView, toExcelWorkbookView } from '../../services/excelViewAdapter.ts'
import { createBlankWorkbook, type WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import type { SheetDrawingRef, SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import type { SheetShapePlacement } from '../../domain/sheet-shapes.ts'
import { bindSheetShapeEditor, type SheetShapeUiRequest } from '../../api/sheet-shape-editors.ts'
import { SHEET_SHAPE_COMMANDS, sheetShapeCommandInput, type SheetShapeCommandInput } from '../../api/sheet-shape-commands.ts'
import { sheetClipboardObjectAxes } from '../../features/sheet-workbench/sheet-clipboard-object-geometry.ts'
import { sheetShapeDrawingGeometry, sheetShapePlacementFromGeometry } from '../../features/sheet-shapes/sheet-shape-placement.ts'
import { changeSheetShapeType, createSheetShape, flipSheetShape, mergeSheetShapeData, patchSheetShape, rotateSheetShape, type SheetShapePatch } from '../../features/sheet-shapes/sheet-shape-authoring.ts'
import { applySheetShapeQuickStyle } from '../../features/sheet-shapes/sheet-shape-quick-styles.ts'
import { editSheetShapeText, patchSheetShapeText } from '../../features/sheet-shapes/sheet-shape-text-edit.ts'
import { createSheetDrawingScene, reconcileSheetDrawingState, sheetDrawingRefAffectedRanges } from '../../features/sheet-drawings/sheet-drawing-host.ts'
import { canEditProtectedRanges, canEditWorksheetProtection, canViewProtectedRanges, canViewWorksheetProtection } from '../../features/sheet-protection/range-protection.ts'
import { prepareSheetImageFiles } from '../../features/sheet-images/sheet-image-io.ts'
import { applySheetSmartArtOperation, layoutSheetSmartArt, type SheetSmartArtOperation } from '../../features/sheet-shapes/sheet-smart-art.ts'
import { sheetSmartArtPresentationShapes } from '../../features/sheet-shapes/sheet-smart-art-presentation.ts'
import { patchSheetDrawingProperties, sheetDrawingObjectEntries, type SheetDrawingPropertiesPatch } from '../../features/sheet-drawings/sheet-drawing-properties.ts'
import { SHEET_DRAWING_PROPERTIES_COMMAND } from '../../api/sheet-drawing-property-commands.ts'
import { detachSheetShapeConnections } from '../../features/sheet-shapes/sheet-shape-connectors.ts'
import { SheetSmartArtComputeService } from '../../features/sheet-shapes/sheet-smart-art-compute.ts'
import { sheetSmartArtStableId } from '../../features/sheet-shapes/sheet-smart-art-id.ts'
import { sheetSmartArtThemeFromShape } from '../../features/sheet-shapes/sheet-smart-art-theme.ts'
import { captureSheetAxisCommandHost } from './sheet-axis-command-host.ts'
import { finishSheetDrawingHostEdit } from './sheet-drawing-command-host.ts'

interface Context {
  readModel?(): WorkbookModel
  layerAccess?(frame: import('../../domain/drawing-affine.ts').DrawingAffineGeometry): 'hidden' | 'view' | 'edit' 
  studio(): OfficeStudio | undefined; workbook(): ExcelWorkbookView; sheetId(): string; userId(): string; active(): boolean
  revision?(): number; historyGeneration?(): number
  selected(): readonly SheetDrawingRef[]; select(refs: readonly SheetDrawingRef[]): void; finishEdit(): boolean
  applyView(view: ExcelWorkbookView): void; changed(): void; focus(): void
}
interface ShapeUiOwner {
  studio?: OfficeStudio
  lifetime: number
  unitId: string
  sheetId: string
  shapeId: string
  revision?: number
  generation?: number
  userId: string
  signature: string
}
export function useSheetShapes(context: Context) {
  const panelOpen = ref(false), objectListOpen = ref(false), smartArtOpen = ref(false), textOpen = ref(false), textDraft = ref(''), toolbarVisible = ref(true), targetId = ref(''), error = ref(''), busy = ref(false),
    textOwner = shallowRef<ShapeUiOwner>()
  const smartArtOwner = shallowRef<NonNullable<typeof textOwner.value>>()
  let controller: AbortController | undefined, lifetime = 0, popupGeneration = 0, disposed = false, closeCurrent: (() => boolean) | undefined
  let popupOwner: { current(): boolean; published(): () => boolean } | undefined
  const smartArtCompute=new SheetSmartArtComputeService(() => context.studio()?.createAuxiliaryWorker('smartArt', context.workbook().id) ?? new Worker(new URL('../../features/sheet-shapes/sheet-smart-art.worker.ts', import.meta.url), { type: 'module' }))
  const model = () => context.studio()?.getWorkbookModel(context.workbook().id ?? '') ?? context.readModel?.() ?? applyExcelWorkbookView(createBlankWorkbook(), context.workbook()),
    shape = computed(() => { const sheet = context.workbook().sheets.find(sheet => sheet.id === context.sheetId()); return sheet?.shapes?.find(shape => shape.id === targetId.value) }),
    selectedShape = computed(() => context.selected().length === 1 && context.selected()[0]?.kind === 'shape' ? context.workbook().sheets.find(sheet => sheet.id === context.sheetId())?.shapes?.find(shape => shape.id === context.selected()[0]!.id) : undefined),
    shapes = computed(() => context.workbook().sheets.find(sheet => sheet.id === context.sheetId())?.shapes ?? []),
    objects = computed(() => {
      if (!objectListOpen.value || !context.active()) return []
      const workbook = model(), sheetId = context.sheetId(), sheet = workbook.sheets.find(item => item.id === sheetId)
      if (!sheet || !canViewWorksheetProtection(sheet, context.userId())) return []
      const scene = createSheetDrawingScene(workbook, sheetId)
      const frames = new Map(scene.objects.map(item => [JSON.stringify([item.ref.kind, item.ref.id]), item.geometry] as const))
      for (const group of scene.state.groups) frames.set(JSON.stringify(['group', group.id]), group.frame)
      return sheetDrawingObjectEntries(workbook, sheetId, scene).flatMap(entry => {
        const frame = frames.get(JSON.stringify([entry.ref.kind, entry.ref.id]))
        if (!frame) return []
        const access = context.layerAccess?.(frame)
        return access === 'hidden' ? [] : [{ ...entry, available: entry.available && access !== 'view' }]
      })
    }),
    modalOpen = computed(() => textOpen.value || smartArtOpen.value || busy.value), editable = computed(() => { const current = model(), sheet = current.sheets.find(sheet => sheet.id === context.sheetId()); return !!sheet && context.active() && canViewWorksheetProtection(sheet, context.userId()) && canEditWorksheetProtection(sheet, context.userId()) })
  function currentInput(input: SheetShapeCommandInput = {}): SheetShapeCommandInput {
    const api = context.studio(), unitId = context.workbook().id
    return { ...input, ...(unitId ? { unitId } : {}), sheetId: context.sheetId(), shapeId: input.shapeId ?? (targetId.value || selectedShape.value?.id),
      expectedRevision: input.expectedRevision ?? (api && unitId ? api.getWorkbookRevision(unitId) : context.revision?.()),
      expectedHistoryGeneration: input.expectedHistoryGeneration ?? (api && unitId ? api.editor.history.captureSavepoint(unitId).generation : context.historyGeneration?.()),
      ...(api && unitId ? { host: input.host ?? { unitId, sheetId: context.sheetId() } } : {}) }
  }
  function finishEdit(): boolean {
    const ownerLifetime = lifetime
    return !disposed && finishSheetDrawingHostEdit(context, () => context.selected()) && ownerLifetime === lifetime
  }
  function run(id: string, value: unknown = {}): boolean {
    if (disposed || !context.active() || !finishEdit()) return false
    try {
      const supplied = sheetShapeCommandInput(value), api = context.studio(), unitId = context.workbook().id, input = currentInput(supplied), signature = JSON.stringify(context.workbook()), sheetId = context.sheetId(), userId = context.userId(), ownerLifetime = lifetime
      const sameHost = () => !disposed && context.active() && context.studio() === api && context.workbook().id === unitId
        && context.sheetId() === sheetId && context.userId() === userId && lifetime === ownerLifetime
        && (!api || !unitId || !api.isDisposed && api.activeWorkbookId === unitId && api.editor.state.activeKind === 'workbook'
          && api.getWorkbookModel(unitId)?.activeSheetId === sheetId && api.editor.history.captureSavepoint(unitId).generation === input.expectedHistoryGeneration)
      if (supplied.unitId !== undefined && supplied.unitId !== unitId || supplied.sheetId !== undefined && supplied.sheetId !== sheetId || supplied.subUnitId !== undefined && supplied.subUnitId !== sheetId) throw new Error('形状命令宿主已切换。')
      if (input.signal?.aborted || !sameHost() || api && unitId && api.getWorkbookRevision(unitId) !== input.expectedRevision
        || (!api || !unitId) && (context.revision?.() !== input.expectedRevision || context.historyGeneration?.() !== input.expectedHistoryGeneration)
        || input.expectedSelection !== undefined && JSON.stringify(input.expectedSelection) !== JSON.stringify(context.selected())) throw new Error('形状内容、选区或历史已更改。')
      const smartOwner=id===SHEET_SHAPE_COMMANDS.smartArt&&input.smartArtOperations&&!input.smartArtPrepared?context.workbook().sheets.find(sheet=>sheet.id===sheetId)?.shapes?.find(shape=>shape.id===input.shapeId):undefined,smart=smartOwner?.shapeData?.smartArt
      if (smart && Object.keys(smart.nodes).length > 128) {
        const operations = input.smartArtOperations!, selection = JSON.stringify(context.selected()),
          authorSignature = sheetSmartArtStableId('smart-art-author', JSON.stringify(smart)),
          operationSignature = sheetSmartArtStableId('smart-art-operations', JSON.stringify(operations)),
          theme = sheetSmartArtThemeFromShape(smartOwner!), themeSignature = theme?.sourceSignature ?? ''
        controller?.abort(); const task = controller = new AbortController(); busy.value = true
        const assertCurrent = () => {
          if (controller !== task || task.signal.aborted || input.signal?.aborted || !sameHost()
            || api && unitId && api.getWorkbookRevision(unitId) !== input.expectedRevision
            || (!api || !unitId) && (context.revision?.() !== input.expectedRevision || context.historyGeneration?.() !== input.expectedHistoryGeneration)
            || JSON.stringify(context.workbook()) !== signature || JSON.stringify(context.selected()) !== selection)
            throw new Error('SmartArt计算作者、选区或宿主已变化。')
        }
        void smartArtCompute.run(smart, operations, { documentId: unitId || `sheet:${sheetId}`, revision: input.expectedRevision,
          generation: input.expectedHistoryGeneration, userId, theme, signal: task.signal, assertCurrent }).then(result => {
          assertCurrent()
          const changed = run(id, { ...input, expectedSelection: JSON.parse(selection),
            smartArtPrepared: { data: result.data, authorSignature, operationSignature, themeSignature } })
          if (changed && smartArtOpen.value && sameHost()) smartArtOwner.value = captureSmartArtOwner()
        }).catch(reason => { if (!task.signal.aborted && sameHost()) error.value = reason instanceof Error ? reason.message : 'SmartArt计算失败。' })
          .finally(() => { if (controller === task) { controller = undefined; busy.value = false } })
        return false
      }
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
        if (changed && sameHost() && !api.isDisposed && api.getWorkbookModel(unitId)
          && api.getWorkbookRevision(unitId) === input.expectedRevision! + 1
          && api.editor.history.captureSavepoint(unitId).generation === input.expectedHistoryGeneration) {
          const next = api.getWorkbookModel(unitId)!; context.applyView(toExcelWorkbookView(next))
        }
      } else {
        const current = cloneModel(model()), sheet = current.sheets.find(sheet => sheet.id === sheetId)
        if (!sheet || !editable.value) return false
        const axes = sheetClipboardObjectAxes(current, sheet), before = structuredClone(current), isInsert = id === SHEET_SHAPE_COMMANDS.insert || id === SHEET_SHAPE_COMMANDS.menuInsert
        let ids: string[] = [], retiredIds: string[] = []
        if (isInsert) { const added = createSheetShape(sheetId, input.create ?? { preset: input.shapeType ?? input.value ?? 'rect' }, sheet.shapes); sheet.shapes = [...sheet.shapes ?? [], added]; ids = [added.id] }
        else {
          const shapeId = input.shapeId, existing = sheet.shapes?.find(shape => shape.id === shapeId)
          if (!existing) return false
          let next: SheetDrawingShapeDTO = existing
          if (id === SHEET_SHAPE_COMMANDS.convertSmartArt) {
            if (!existing.shapeData?.smartArt) return false
            const added = sheetSmartArtPresentationShapes(existing, input.conversionIds ?? existing.shapeData.smartArt.presentationOrder.map(() => crypto.randomUUID())), candidateIds = new Set(sheet.shapes!.map(shape => shape.id))
            if (added.some(shape => candidateIds.has(shape.id))) throw new Error('转换后的形状ID冲突。')
            const originals = sheet.shapes!, byId = new Map(originals.map(shape => [shape.id, shape])), detached = new Map(detachSheetShapeConnections(originals, new Set([existing.id]), { shapes: originals, geometry: shape => sheetShapeDrawingGeometry(byId.get(shape.id)!, axes) }).map(shape => [shape.id, shape])), state = structuredClone(createSheetDrawingScene(current, sheetId).state), replacements = added.map(shape => ({kind:'shape' as const,id:shape.id})), replace = (refs: SheetDrawingRef[]) => refs.flatMap(ref => ref.kind === 'shape' && ref.id === existing.id ? replacements : [ref])
            state.rootOrder = replace(state.rootOrder); for (const group of state.groups) group.members = replace(group.members); state.revision++; sheet.drawingState = state
            sheet.shapes = sheet.shapes!.flatMap(shape => shape.id === existing.id ? added : [detached.get(shape.id)!]); ids = added.map(shape => shape.id); retiredIds = [existing.id]
          } else if (input.smartArtOperations) {
            let smartArt = existing.shapeData?.smartArt; if (!smartArt) return false
            const theme=sheetSmartArtThemeFromShape(existing)
            if(input.smartArtPrepared){if(input.smartArtPrepared.authorSignature!==sheetSmartArtStableId('smart-art-author',JSON.stringify(smartArt))||input.smartArtPrepared.operationSignature!==sheetSmartArtStableId('smart-art-operations',JSON.stringify(input.smartArtOperations))||input.smartArtPrepared.themeSignature!==(theme?.sourceSignature??''))throw new Error('SmartArt计算结果已失效。');smartArt=input.smartArtPrepared.data}
            else{for (const operation of input.smartArtOperations) smartArt = applySheetSmartArtOperation(smartArt, operation,{userId,theme});if (smartArt.structureDirty) smartArt = layoutSheetSmartArt(smartArt,{...smartArt.viewport,userId,theme})}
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
        const refs = ids.map(id => ({ kind: 'shape' as const, id })), affected = [...refs,...retiredIds.map(id=>({kind:'shape' as const,id}))], ranges = [...sheetDrawingRefAffectedRanges(before, sheetId, affected), ...sheetDrawingRefAffectedRanges(current, sheetId, affected)]
        if (!canViewProtectedRanges(sheet, ranges, userId) || !canEditProtectedRanges(sheet, ranges, userId)) throw new Error('没有编辑形状完整范围的权限。')
        if (!sameHost() || JSON.stringify(context.workbook()) !== signature) throw new Error('形状编辑目标已更改。')
        changed = JSON.stringify(before) !== JSON.stringify(current); if (changed) { const view = toExcelWorkbookView(current); if (!unitId) delete view.id; context.applyView(view); if (sameHost()) context.select(refs) }
      }
      if (changed && sameHost() && (!api || !unitId || !api.isDisposed && !!api.getWorkbookModel(unitId)
        && api.getWorkbookRevision(unitId) === input.expectedRevision! + 1
        && api.editor.history.captureSavepoint(unitId).generation === input.expectedHistoryGeneration)) context.changed()
      error.value = ''; return changed
    } catch (reason) { error.value = reason instanceof Error ? reason.message : '形状编辑失败。'; return false }
  }
  function open(request: SheetShapeUiRequest): boolean {
    if (!context.active() || request.unitId !== context.workbook().id || request.sheetId !== context.sheetId()
      || !finishEdit()) return false
    if (request.shapeId) targetId.value = request.shapeId
    if (request.kind === 'objects') objectListOpen.value = !request.close
    else if (request.kind === 'format') panelOpen.value = !request.close
    else if (request.kind === 'toggle-toolbar') toolbarVisible.value = !toolbarVisible.value
    else if (request.kind === 'text') openText(request.shapeId)
    return true
  }
  function openText(id = selectedShape.value?.id ?? targetId.value): void {
    if (!finishEdit()) return
    const workbook = model(), current = workbook.sheets.find(sheet => sheet.id === context.sheetId())?.shapes?.find(shape => shape.id === id), api = context.studio(), unitId = context.workbook().id
    if (!current || current.shapeData?.connector || current.shapeData?.formulaBinding || !editable.value) return
    if (textOpen.value && textOwner.value?.shapeId === current.id) return
    if (current.shapeData?.smartArt) { openSmartArt(current.id); return }
    targetId.value = current.id; textDraft.value = current.shapeData?.text?.text ?? ''; textOpen.value = true
    textOwner.value = { studio: api, lifetime, unitId: unitId ?? '', sheetId: context.sheetId(), shapeId: current.id, revision: api && unitId ? api.getWorkbookRevision(unitId) : context.revision?.(), generation: api && unitId ? api.editor.history.captureSavepoint(unitId).generation : context.historyGeneration?.(), userId: context.userId(), signature: JSON.stringify(current) }
  }
  function captureSmartArtOwner() {
    const current = shape.value, api = context.studio(), unitId = context.workbook().id
    if (!current?.shapeData?.smartArt) return undefined
    return { studio: api, lifetime, unitId: unitId ?? '', sheetId: context.sheetId(), shapeId: current.id, revision: api && unitId ? api.getWorkbookRevision(unitId) : context.revision?.(), generation: api && unitId ? api.editor.history.captureSavepoint(unitId).generation : context.historyGeneration?.(), userId: context.userId(), signature: JSON.stringify(current) }
  }
  function openSmartArt(id = selectedShape.value?.id ?? targetId.value): void {
    if (!editable.value || !context.active() || !finishEdit() || !id) return
    targetId.value = id; const owner = captureSmartArtOwner(); if (!owner) return
    smartArtOwner.value = owner; smartArtOpen.value = true; error.value = ''
  }
  const smartArtCurrent = computed(() => {
    const owner = smartArtOwner.value, current = shape.value, api = context.studio()
    return !!owner && !disposed && context.active() && owner.studio === api && owner.lifetime === lifetime
      && owner.userId === context.userId() && owner.sheetId === context.sheetId() && owner.unitId === (context.workbook().id ?? '')
      && current?.id === owner.shapeId && JSON.stringify(current) === owner.signature
      && (!!api && !!owner.unitId || context.revision?.() === owner.revision && context.historyGeneration?.() === owner.generation)
      && (!api || !owner.unitId || !api.isDisposed && !!api.getWorkbookModel(owner.unitId)
        && api.activeWorkbookId === owner.unitId && api.editor.state.activeKind === 'workbook'
        && api.getWorkbookModel(owner.unitId)!.activeSheetId === owner.sheetId
        && api.getWorkbookRevision(owner.unitId) === owner.revision && api.editor.history.captureSavepoint(owner.unitId).generation === owner.generation)
  })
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
      if (disposed || !context.active() || owner.studio !== api || owner.lifetime !== lifetime || owner.userId !== context.userId() || owner.sheetId !== context.sheetId() || owner.unitId !== (context.workbook().id ?? '') || JSON.stringify(current) !== owner.signature || api && owner.unitId && (api.isDisposed || !api.getWorkbookModel(owner.unitId) || api.getWorkbookRevision(owner.unitId) !== owner.revision || api.editor.history.captureSavepoint(owner.unitId).generation !== owner.generation)) throw new Error('形状文字或宿主已更改，请重新打开编辑。')
      if ((!api || !owner.unitId) && (context.revision?.() !== owner.revision || context.historyGeneration?.() !== owner.generation)) throw new Error('形状文字或历史已更改，请重新打开编辑。')
      if ((current.shapeData?.text?.text ?? '') === textDraft.value) { closeText(); return }
      const text = editSheetShapeText(current.shapeData?.text ?? { text: '' }, textDraft.value, context.userId())
      if (run(SHEET_SHAPE_COMMANDS.text, { shapeId: current.id, text, unitId: owner.unitId || undefined, sheetId: owner.sheetId,
        expectedRevision: owner.revision, expectedHistoryGeneration: owner.generation })) { textOpen.value = false; textOwner.value = undefined }
    } catch (reason) { error.value = reason instanceof Error ? reason.message : '形状文字提交失败。' }
  }
  function placement(kind: SheetShapePlacement['kind']): void { const current = shape.value, workbook = model(), sheet = workbook.sheets.find(sheet => sheet.id === context.sheetId()); if (current && sheet) { const axes = sheetClipboardObjectAxes(workbook, sheet); patch({ placement: sheetShapePlacementFromGeometry(sheetShapeDrawingGeometry(current, axes), kind, axes) }) } }
  function patch(value: SheetShapePatch): boolean { return run(SHEET_SHAPE_COMMANDS.update, { shapeId: targetId.value || selectedShape.value?.id, patch: value }) }
  function captureLayerEdit() {
    const api = context.studio(), view = context.workbook(), unit = view.id, sheet = context.sheetId(), user = context.userId(), owner = lifetime, popup = popupGeneration
    const revision = api && unit && !api.isDisposed ? api.getWorkbookRevision(unit) : context.revision?.()
    const generation = api && unit && !api.isDisposed ? api.editor.history.captureSavepoint(unit).generation : context.historyGeneration?.()
    return () => !disposed && owner === lifetime && popup === popupGeneration && objectListOpen.value && context.active() && context.userId() === user
      && context.studio() === api && context.workbook() === view && view.id === unit && context.sheetId() === sheet && !api?.isDisposed
      && (api && unit ? api.editor.history.captureSavepoint(unit).generation : context.historyGeneration?.()) === generation
      && (api && unit ? api.getWorkbookRevision(unit) : context.revision?.()) === revision
  }
  function patchObject(ref: SheetDrawingRef, properties: SheetDrawingPropertiesPatch): boolean {
    return patchObjects([ref], properties)
  }
  function patchObjects(refs: readonly SheetDrawingRef[], properties: SheetDrawingPropertiesPatch): boolean {
    if (!refs.length || disposed || !editable.value || !context.active() || !finishEdit()) return false
    const host = captureSheetAxisCommandHost(context), api = host.studio, unitId = host.view.id, sheetId = host.sheetId, userId = context.userId(),
      ownerLifetime = lifetime, signature = JSON.stringify(host.view),
      revision = api && unitId ? api.getWorkbookRevision(unitId) : undefined,
      generation = api && unitId ? api.editor.history.captureSavepoint(unitId).generation : undefined
    const sameHost = () => !disposed && lifetime === ownerLifetime && host.sameTarget() && context.userId() === userId
      && (!api || !unitId || api.editor.history.captureSavepoint(unitId).generation === generation)
    const published = () => sameHost() && (!api || !unitId || api.getWorkbookRevision(unitId) === revision! + 1)
    try {
      let changed = false
      if (api && unitId) {
        changed = api.executeCommandSync(SHEET_DRAWING_PROPERTIES_COMMAND, { unitId, sheetId, selection: refs.map(ref => ({ ...ref })), properties, expectedRevision: revision, expectedHistoryGeneration: generation, host: { unitId, sheetId } }) === true
        if (changed && published()) context.applyView(toExcelWorkbookView(api.getWorkbookModel(unitId)!))
      } else {
        const workbook = cloneModel(model()), sheet = workbook.sheets.find(sheet => sheet.id === sheetId)!, ranges = sheetDrawingRefAffectedRanges(workbook, sheetId, refs), before = JSON.stringify(workbook)
        if (!canViewProtectedRanges(sheet, ranges, userId) || !canEditProtectedRanges(sheet, ranges, userId)) throw new Error('没有设置绘图完整范围属性的权限。')
        patchSheetDrawingProperties(workbook, sheetId, refs, properties); changed = before !== JSON.stringify(workbook)
        if (!sameHost() || JSON.stringify(context.workbook()) !== signature) throw new Error('绘图属性宿主已更改。')
        if (changed) { const view = toExcelWorkbookView(workbook); if (!unitId) delete view.id; context.applyView(view) }
      }
      if (changed && published()) context.changed(); error.value = ''; return changed
    } catch (reason) { error.value = reason instanceof Error ? reason.message : '绘图属性更新失败。'; return false }
  }
  async function picture(files: readonly File[]): Promise<void> {
    const current = shape.value
    if (!current || files.length !== 1) return
    controller?.abort(); const task = controller = new AbortController(), signature = JSON.stringify(current), host = captureSheetAxisCommandHost(context),
      ownerLifetime = lifetime, userId = context.userId(), api = host.studio, unitId = host.view.id,
      revision = api && unitId ? api.getWorkbookRevision(unitId) : context.revision?.(),
      generation = api && unitId ? api.editor.history.captureSavepoint(unitId).generation : context.historyGeneration?.(); busy.value = true
    try { const resources = await prepareSheetImageFiles(files, { signal: task.signal }); if (controller !== task || task.signal.aborted || disposed || lifetime !== ownerLifetime
      || !host.sameTarget() || userId !== context.userId() || signature !== JSON.stringify(shape.value)
      || (api && unitId ? api.getWorkbookRevision(unitId) !== revision || api.editor.history.captureSavepoint(unitId).generation !== generation
        : context.revision?.() !== revision || context.historyGeneration?.() !== generation)) return
      patch({ shapeData: { ...current.shapeData ?? { version: 1 }, fill: { kind: 'picture', picture: { resource: resources[0]!, mode: 'stretch' } } } })
    } catch (reason) { if (!task.signal.aborted) error.value = reason instanceof Error ? reason.message : '无法读取形状图片。' }
    finally { if (controller === task) { controller = undefined; busy.value = false } }
  }
  const closeText = () => { textOpen.value = false; textOwner.value = undefined }
  function capturePopupOwner() {
    const host = captureSheetAxisCommandHost(context), userId = context.userId(), ownerLifetime = lifetime,
      dialog = popupGeneration, selection = JSON.stringify(context.selected()), api = host.studio, unitId = host.view.id,
      generation = api && unitId && !api.isDisposed && api.getWorkbookModel(unitId) ? api.editor.history.captureSavepoint(unitId).generation : undefined
    const current = () => !disposed && lifetime === ownerLifetime && dialog === popupGeneration && host.sameTarget() && context.userId() === userId
      && JSON.stringify(context.selected()) === selection
      && (!api || !unitId || api.editor.history.captureSavepoint(unitId).generation === generation)
    return { current, published: () => { const published = host.publishedCurrent(); return () => current() && published() } }
  }
  watch([panelOpen, objectListOpen, smartArtOpen, textOpen], (next, before) => {
    if (next.some((open, index) => open && !before[index])) { popupGeneration++; popupOwner = capturePopupOwner(); closeCurrent = undefined }
    if (before.some((open, index) => open && !next[index])) closeCurrent = popupOwner?.current() ? popupOwner.published() : undefined
  }, { flush: 'sync' })
  const afterClose = () => { const current = closeCurrent; closeCurrent = undefined; void nextTick(() => { if (current?.() && !modalOpen.value && !panelOpen.value && !objectListOpen.value) context.focus() }) }
  watch(selectedShape, (value,before) => { if(value?.id!==before?.id){controller?.abort();busy.value=false}if (smartArtOpen.value && value?.id !== smartArtOwner.value?.shapeId) { smartArtOpen.value = false; smartArtOwner.value = undefined }; if (value) targetId.value = value.id })
  watch([context.studio, () => context.workbook().id], ([api, unitId], _previous, cleanup) => { if (api && unitId) { const owner = bindSheetShapeEditor(api, unitId, open); cleanup(() => owner.dispose()) } }, { immediate: true })
  watch([context.studio, context.active, () => context.workbook().id, context.sheetId, context.userId, () => {
    const api = context.studio(), unitId = context.workbook().id
    return api && unitId && !api.isDisposed && api.getWorkbookModel(unitId) ? api.editor.history.captureSavepoint(unitId).generation : undefined
  }], () => { lifetime++; closeCurrent = undefined; controller?.abort(); busy.value = false; panelOpen.value = objectListOpen.value = smartArtOpen.value = false; smartArtOwner.value = undefined; closeText(); targetId.value = ''; error.value = '' }, { flush: 'sync' })
  onScopeDispose(() => { disposed = true; lifetime++; closeCurrent = undefined; controller?.abort(); smartArtCompute.dispose() })
  return { panelOpen, objectListOpen, smartArtOpen, smartArtCurrent, textOpen, textDraft, toolbarVisible, selectedShape, targetId, shape, shapes, objects, modalOpen, editable, error, busy,
    run, patch, patchObject, patchObjects, captureLayerEdit, picture, placement, openText, confirmText, closeText, openSmartArt, smartArtOperation, convertSmartArt, afterClose }
}
