import { SheetAxes, type SheetAxis } from '../../domain/sheet-axis-structure.ts'
import { getCurrentScope, onScopeDispose, nextTick, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { createBlankWorkbook, type CellRange } from '../../domain/model.ts'
import { sheetColumnWidth, sheetRowHeight } from '../../domain/sheet-axis.ts'
import { applyExcelWorkbookView, toExcelWorkbookView, type ExcelWorkbookView } from '../../services/excelViewAdapter.ts'
import { applySheetViewAxisDimensionCommand, SHEET_AXIS_DIMENSION_COMMANDS, sheetAxisDimensionActionForCommand,
  sheetAxisDimensionCommandInput, sheetAxisDimensionTargetRanges, type SheetAxisDimensionCommandInput } from '../../features/sheet-workbench/sheet-axis-dimensions.ts'
import { canEditWorksheetProtection, canViewWorksheetProtection } from '../../features/sheet-protection/range-protection.ts'
import { measureSpreadsheetText } from '../../rendering/spreadsheet/text-metrics.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { captureSheetAxisCommandHost, type SheetAxisHostChangeOptions } from './sheet-axis-command-host.ts'
import { createSheetValidationTagOptionsResolver } from '../../features/sheet-validation/validation-cell-options.ts'
import { assertSheetAxisCommandOwner, type SheetAxisCommandOwner } from '../../features/sheet-workbench/sheet-axis-gesture.ts'

interface SheetAxisUiContext {
  studio(): OfficeStudio | undefined
  workbook(): ExcelWorkbookView
  sheetId(): string
  ranges(): CellRange[]
  userId(): string
  region(): string
  active(): boolean
  finishEdit(): boolean
  commandOwner?(): SheetAxisCommandOwner
  prepareView?(view: ExcelWorkbookView, previous: ExcelWorkbookView): ExcelWorkbookView | Promise<ExcelWorkbookView>
  applyView(view: ExcelWorkbookView): void
  changed(options?: SheetAxisHostChangeOptions): void
  focus(): void
}
export interface SheetAxisSizeRequest {
  axis: SheetAxis
  value: number
  sheetId: string
  count: number
}
interface PendingAxisSize {
  request: SheetAxisSizeRequest
  input: SheetAxisDimensionCommandInput
  unitId?: string
  signature: string
  studio?: OfficeStudio
  userId: string
  region: string
  generation: number
}

export function useSheetAxisDimensions(context: SheetAxisUiContext) {
  const pending = shallowRef<PendingAxisSize | null>(null), axisSizeError = ref('')
  let contextGeneration = 0, disposed = false
  let submitting: PendingAxisSize | undefined, closeCurrent: (() => boolean) | undefined
  if (getCurrentScope()) onScopeDispose(() => { disposed = true; contextGeneration++; pending.value = null; closeCurrent = undefined })
  function currentOwner(): SheetAxisCommandOwner {
    if (context.commandOwner) return context.commandOwner()
    const studio = context.studio(), id = context.workbook().id
    return { expectedUserId: context.userId(), ...(studio && id ? { expectedRevision: studio.getWorkbookRevision(id),
      expectedHistoryGeneration: studio.editor.history.captureSavepoint(id).generation } : {}) }
  }
  function cancelAxisSize(): void {
    if (pending.value) closeCurrent = captureDimensionHost().publishedCurrent()
    pending.value = null
    axisSizeError.value = ''
  }
  watch([context.studio, () => context.workbook().id ?? context.workbook().name, context.sheetId, context.active, context.userId, context.region],
    () => { contextGeneration++; pending.value = null; closeCurrent = undefined; axisSizeError.value = '' }, { flush: 'sync' })
  function captureDimensionHost() {
    const generation = contextGeneration, host = captureSheetAxisCommandHost(context), userId = context.userId(), region = context.region()
    const sameTarget = () => !disposed && host.sameTarget() && generation === contextGeneration && context.userId() === userId && context.region() === region
    const sourceCurrent = () => host.sourceCurrent() && sameTarget()
    const publishedCurrent = (revision?: number) => {
      const current = host.publishedCurrent(revision)
      return () => current() && sameTarget()
    }
    return { ...host, generation, userId, region, sameTarget, sourceCurrent, publishedCurrent }
  }
  function afterAxisSizeClose(): void {
    const current = closeCurrent
    closeCurrent = undefined
    void nextTick(() => { if (!pending.value && current?.()) context.focus() })
  }
  async function runAxisDimensionCommand(commandId: string, params?: unknown, dialog?: PendingAxisSize): Promise<boolean> {
    const valid = () => !disposed && (!dialog || pending.value === dialog)
    if (!valid() || !context.active()) return false
    const input = sheetAxisDimensionCommandInput(params), action = sheetAxisDimensionActionForCommand(commandId)
    if (!action) return false
    assertSheetAxisCommandOwner(input, currentOwner())
    const beforeEdit = captureDimensionHost()
    if (!context.finishEdit() || !valid() || !beforeEdit.sameTarget()) return false
    assertSheetAxisCommandOwner(input, currentOwner())
    const host = captureDimensionHost(), { view: workbook, studio, userId, region } = host
    if (!host.sameTarget()) return false
    const sheetId = input.sheetId ?? input.subUnitId ?? context.sheetId()
    if (input.host === 'workbench' && (sheetId !== context.sheetId() || input.unitId !== undefined && input.unitId !== workbook.id)) throw new Error('行列操作宿主已更改。')
    const ranges = input.ranges ?? input.selections ?? (input.range ? [input.range] : context.ranges())
    const request: SheetAxisDimensionCommandInput = { ...input, ranges, sheetId, unitId: input.unitId ?? workbook.id }
    if (studio && workbook.id) {
      const changed = studio.executeCommandSync<SheetAxisDimensionCommandInput, boolean>(commandId, request)
      if (!changed) return false
      if (request.unitId === workbook.id && host.sameTarget()) {
        const model = studio.getWorkbookModel(request.unitId)
        if (!model) return true
        const revision = studio.getWorkbookRevision(request.unitId)
        const next = toExcelWorkbookView(model)
        if (!host.sameTarget() || studio.getWorkbookRevision(request.unitId) !== revision) return true
        context.applyView(next)
        if (host.sameTarget() && studio.getWorkbookRevision(request.unitId) === revision) {
          context.changed({ syncSelection: false, current: host.publishedCurrent(revision) })
        }
      }
      return true
    }
    if (input.unitId !== undefined && input.unitId !== workbook.id) throw new Error('找不到目标工作簿。')
    const sourceSignature = JSON.stringify(workbook), candidate = cloneModel(workbook)
    const sourceMatches = () => {
      if (!valid()) return false
      assertSheetAxisCommandOwner(input, currentOwner())
      return host.sourceCurrent() && JSON.stringify(context.workbook()) === sourceSignature && host.sourceCurrent()
    }
    if (!sourceMatches()) return false
    const sheet = candidate.sheets.find(item => item.id === sheetId)
    if (!sheet || !canViewWorksheetProtection(sheet, userId)) throw new Error('找不到可访问的目标工作表。')
    const normalized = sheetAxisDimensionCommandInput(request)
    const validationWorkbook = action.kind === 'auto' || action.kind === 'grow' ? applyExcelWorkbookView(createBlankWorkbook(), candidate, region) : undefined
    if (!host.sourceCurrent()) return false
    const changed = applySheetViewAxisDimensionCommand(sheet, normalized.ranges?.map(range => 'startCol' in range ? range
      : { startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn }) ?? [],
      action, normalized, userId, { measure: studio?.sheetTextMeasure ?? measureSpreadsheetText, region, styleContext: candidate, userId,
        validationTagOptions: validationWorkbook ? createSheetValidationTagOptionsResolver(validationWorkbook, sheet.id, userId, region) : undefined })
    if (!changed || !sourceMatches()) return false
    const next = await (context.prepareView?.(candidate, cloneModel(workbook)) ?? candidate)
    if (!sourceMatches()) return false
    if (workbook.id === undefined) delete next.id
    else next.id = workbook.id
    const preparedSignature = JSON.stringify(next)
    if (!host.sourceCurrent()) return false
    context.applyView(next)
    if (host.sameTarget() && JSON.stringify(context.workbook()) === preparedSignature && host.sameTarget()) {
      const current = host.publishedCurrent()
      if (current()) context.changed({ current })
    }
    return true
  }
  function openAxisSizeDialog(axis: SheetAxis, params?: unknown): void {
    if (disposed || !context.active()) return
    const args = sheetAxisDimensionCommandInput(params), beforeEdit = captureDimensionHost()
    assertSheetAxisCommandOwner(args, currentOwner())
    if (!context.finishEdit() || !beforeEdit.sameTarget()) return
    assertSheetAxisCommandOwner(args, currentOwner())
    const host = captureDimensionHost(), { view: workbook, studio, userId, region, generation } = host
    if (!host.sameTarget()) return
    const input = args, sheetId = input.sheetId ?? input.subUnitId ?? context.sheetId()
    if (sheetId !== context.sheetId() || input.unitId !== undefined && input.unitId !== workbook.id) throw new Error('行列操作宿主已更改。')
    const sheet = workbook.sheets.find(item => item.id === sheetId)
    if (!sheet || !canViewWorksheetProtection(sheet, userId)) throw new Error('找不到可访问的目标工作表。')
    if (!canEditWorksheetProtection(sheet, userId)) throw new Error('此工作表受保护，当前用户不能调整行列尺寸。')
    const normalized = sheetAxisDimensionCommandInput({ ...input, ranges: input.ranges ?? input.selections ?? (input.range ? [input.range] : context.ranges()) })
    const anchorIndex = input.index ?? (axis === SheetAxes.Row ? input.anchorRow : input.anchorCol)
    const ranges = sheetAxisDimensionTargetRanges(sheet, axis, normalized.ranges?.map(range => 'startCol' in range ? range
      : { startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn }) ?? [], anchorIndex)
    if (!ranges.length) return
    const anchor = anchorIndex ?? (axis === SheetAxes.Row ? ranges[0]!.startRow : ranges[0]!.startCol)
    const unitId = workbook.id
    const state: PendingAxisSize = { request: { axis, sheetId, value: axis === SheetAxes.Row ? sheetRowHeight(sheet, anchor) : sheetColumnWidth(sheet, anchor),
      count: ranges.reduce((sum, range) => sum + (axis === SheetAxes.Row ? range.endRow - range.startRow + 1 : range.endCol - range.startCol + 1), 0) },
      studio, unitId, userId, region, generation, signature: studio && unitId ? '' : JSON.stringify(workbook), input: {
        unitId, sheetId, ranges, ...currentOwner(), host: 'workbench' } }
    if (!host.sourceCurrent()) return
    closeCurrent = undefined
    pending.value = state
    axisSizeError.value = ''
  }
  async function confirmAxisSize(value: number): Promise<void> {
    const state = pending.value
    if (!state || submitting === state || !context.active()) return
    submitting = state
    axisSizeError.value = ''
    try {
      if (state !== pending.value || state.generation !== contextGeneration || state.studio !== context.studio() || state.unitId !== context.workbook().id
        || state.request.sheetId !== context.sheetId() || state.userId !== context.userId() || state.region !== context.region()) throw new Error('目标工作簿、工作表、用户或区域设置已切换，请重新打开尺寸设置。')
      if ((!state.studio || !state.unitId) && state.signature !== JSON.stringify(context.workbook())) throw new Error('工作簿已更改，请重新打开尺寸设置。')
      const changed = await runAxisDimensionCommand(state.request.axis === SheetAxes.Row ? SHEET_AXIS_DIMENSION_COMMANDS.rowHeight : SHEET_AXIS_DIMENSION_COMMANDS.columnWidth, { ...state.input, value }, state)
      if (pending.value !== state) return
      if (changed || state.request.value === value) cancelAxisSize()
      else axisSizeError.value = '未应用行列尺寸，请重试或取消。' 
    } catch (error: unknown) { if (pending.value === state) axisSizeError.value = error instanceof Error ? error.message : '无法设置行列尺寸。' }
    finally { if (submitting === state) submitting = undefined }
  }
  return { pending, axisSizeError, openAxisSizeDialog, runAxisDimensionCommand, confirmAxisSize, cancelAxisSize, afterAxisSizeClose }
}
