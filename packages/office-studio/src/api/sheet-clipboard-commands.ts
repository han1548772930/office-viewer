import { SheetCopyTypes, SheetPasteModes } from '../domain/sheet-clipboard-modes.ts'
import type { OfficeStudio, WorkbookCommitOptions } from './office-studio.ts'
import type { ApiSheetSelection, Disposable } from './events.ts'
import type { CellRange, WorkbookModel } from '../domain/model.ts'
import { cloneModel } from '../domain/serialization.ts'
import { OFFICE_EMBEDDED_SHEET_DRAWING, readOfficeEmbeddedSheetDrawing } from '../domain/office-embedded-anchor'
import { captureOfficeEmbedSnapshot } from '../features/embedding/office-embed-runtime'
import { officeEmbedStoredAnchor } from '../features/embedding/office-embed-storage'
import { equivalentModelData } from '../platform/commands/model-equivalence.ts'
import type { HistorySavepoint } from '../platform/history/history-types.ts'
import { toExcelWorkbookView } from '../services/excelViewAdapter.ts'
import { validateSheetRangeChangedValues } from '../features/sheet-workbench/sheet-range-editor-validation.ts'
import { normalizeSheetCommandRange, sheetRangesEqual, type SheetCommandRange } from '../features/sheet-workbench/sheet-range-command.ts'
import { copySheetImageObjects, pasteSheetImageObjects } from './sheet-image-object-clipboard.ts'
import { SHEET_IMAGE_OBJECT_COMMANDS, sheetImageObjectClipboardFromHtml, sheetImageObjectClipboardIdFromHtml } from '../features/sheet-images/sheet-image-object-clipboard.ts'
import { applySheetClipboardPastePlan, assertSheetClipboardStructureEditable, assertSheetClipboardWorkbookChangesEditable, captureSheetClipboard, createSheetClipboardPastePlan,
  cloneSheetClipboardWorkbookResources, parseSheetClipboardHtml, parseSheetClipboardText,
  resolveSheetClipboardCommand, SHEET_CLIPBOARD_COMMAND_IDS, SHEET_CLIPBOARD_WORKBOOK_RESOURCE_KEYS, sheetClipboardContent, sheetClipboardIdFromHtml, sheetClipboardPasteMode,
  sheetClipboardChangedColumnWidthRanges, sheetClipboardChangedValueRanges, equivalentSheetClipboardWorkbooks, normalizeSheetClipboardContentAliases,
  type SheetClipboardCommandInput, type SheetClipboardCopyResult, type SheetClipboardLocation, type SheetClipboardPasteResult,
  type SheetClipboardRecentPaste, type SheetClipboardSnapshot, type SheetClipboardWorkbookResources, type SheetClipboardPastePlan } from '../features/sheet-workbench/sheet-clipboard.ts'
import type { OfficeComputeClient } from '../compute/client.ts'
import { ComputeError } from '../compute/errors.ts'
import { planSheetRangeInWorker, sheetRangeAsyncOptions, type SheetRangePlanOutcome } from '../features/sheet-workbench/sheet-range-worker-plan.ts'
import { copyWorkbookFormulaClock } from '../features/formula/workbook-formula-clock.ts'
import { OfficeOleError } from '../domain/office-ole-attachment'
import { officeOleClipboardIo, prepareSheetClipboardOle, sheetClipboardOleNeedsPreparation } from '../features/attachments/office-ole-clipboard-transport'
import { sheetClipboardChangeEvent, sheetClipboardPasteEvent } from './sheet-clipboard-events'
import { sheetClipboardLinkTargetName } from '../features/sheet-workbench/sheet-clipboard-external-links.ts'
import { runCrossWorkbookCut } from './sheet-clipboard-cross-cut.ts'
import { isSheetClipboardObjectDataSheet } from '../features/sheet-workbench/sheet-clipboard-object-data.ts'
import { clipboardFormulaSourceCapacity } from '../features/sheet-workbench/sheet-clipboard-object-formulas.ts'
import { clipboardPivotDependencyCounts, clipboardPivotDependencyReads } from '../features/sheet-workbench/sheet-clipboard-cross-pivots.ts'
import { assertNativeCellMetadataCopyAccess, nativeCellMetadataCopyReads } from '../features/sheet-workbench/sheet-cell-metadata-clipboard.ts'

const failure = (reason: NonNullable<SheetClipboardPasteResult['reason']>): SheetClipboardPasteResult => ({ accepted: false, changed: false, ranges: [], issues: [], reason })
const copyFailure = (): SheetClipboardCopyResult => ({ accepted: false, plain: '', html: '' })
function record(value: unknown): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('剪贴板命令参数无效。')
  return value as Record<string, unknown>
}
function commandRange(value: unknown): CellRange {
  return normalizeSheetCommandRange(record(value) as unknown as SheetCommandRange)
}

export function parseSheetClipboardCommandInput(params: unknown): SheetClipboardCommandInput {
  if (params === undefined) return {}
  const input = record(params)
  for (const key of ['unitId', 'sheetId', 'subUnitId', 'clipboardId', 'value', 'mode', 'type']) {
    const value = input[key]
    if (value !== undefined && (typeof value !== 'string' || ['unitId', 'sheetId', 'subUnitId', 'clipboardId'].includes(key) && !value.trim())) {
      throw new TypeError(`剪贴板参数 ${key} 无效。`)
    }
  }
  for (const key of ['expectedRevision', 'expectedHistoryGeneration']) if (input[key] !== undefined
    && (!Number.isSafeInteger(input[key]) || Number(input[key]) < (key === 'expectedRevision' ? 0 : 1))) throw new TypeError('剪贴板内容或历史版本无效。')
  if (input.sheetId !== undefined && input.subUnitId !== undefined && input.sheetId !== input.subUnitId) throw new TypeError('工作表标识不一致。')
  const content = normalizeSheetClipboardContentAliases(input)
  if (input.imageIds !== undefined && (!Array.isArray(input.imageIds) || !input.imageIds.length
    || input.imageIds.some(id => typeof id !== 'string' || !id.trim()) || new Set(input.imageIds).size !== input.imageIds.length)) throw new TypeError('图片对象选区无效。')
  const result: SheetClipboardCommandInput = {
    ...sheetRangeAsyncOptions(input),
    unitId: input.unitId as string | undefined, sheetId: input.sheetId as string | undefined, subUnitId: input.subUnitId as string | undefined,
    clipboardId: input.clipboardId as string | undefined, ...content, value: input.value as string | undefined,
    ...(input.imageIds === undefined ? {} : { imageIds: [...input.imageIds as string[]] }),
    type: input.type as SheetClipboardCommandInput['type'],
    expectedRevision: input.expectedRevision as number | undefined, expectedHistoryGeneration: input.expectedHistoryGeneration as number | undefined,
    ...(input.mode === undefined && input.value === undefined && input.type === undefined ? {} : {
      mode: sheetClipboardPasteMode(input.mode as string | undefined, input.value as string | undefined, undefined, input.type as string | undefined),
    }),
    ...(input.range === undefined ? {} : { range: commandRange(input.range) }),
  }
  if (input.target !== undefined) {
    const target = record(input.target)
    if (typeof target.unitId !== 'string' || !target.unitId.trim() || typeof (target.sheetId ?? target.subUnitId) !== 'string'
      || !String(target.sheetId ?? target.subUnitId).trim() || target.sheetId !== undefined && target.subUnitId !== undefined && target.sheetId !== target.subUnitId) {
      throw new TypeError('剪贴板目标标识无效。')
    }
    const location = { unitId: target.unitId, sheetId: String(target.sheetId ?? target.subUnitId), range: commandRange(target.range) }
    if (result.unitId !== undefined && result.unitId !== location.unitId || (result.sheetId ?? result.subUnitId) !== undefined
      && (result.sheetId ?? result.subUnitId) !== location.sheetId || result.range !== undefined && !sheetRangesEqual(commandRange(result.range), location.range)) {
      throw new TypeError('剪贴板目标参数不一致。')
    }
    result.target = location
  }
  if (input.host !== undefined) {
    const host = record(input.host)
    if (typeof host.unitId !== 'string' || !host.unitId.trim() || typeof host.sheetId !== 'string' || !host.sheetId.trim()) throw new TypeError('剪贴板宿主标识无效。')
    result.host = { unitId: host.unitId, sheetId: host.sheetId }
  }
  return result
}

function locationFor(api: OfficeStudio, input: SheetClipboardCommandInput): SheetClipboardLocation | undefined {
  if (input.target) return { unitId: input.target.unitId, sheetId: input.target.sheetId ?? input.target.subUnitId!, range: commandRange(input.target.range) }
  const unitId = input.unitId ?? api.activeWorkbookId, workbook = api.getWorkbookModel(unitId)
  if (!workbook) return undefined
  const sheetId = input.sheetId ?? input.subUnitId ?? workbook.activeSheetId
  const selection = api.getSelectionState(unitId, sheetId), active = selection?.ranges[selection.activeRangeIndex]
  const range = input.range === undefined ? active && commandRange(active) : commandRange(input.range)
  return range ? { unitId, sheetId, range } : undefined
}

function currentTarget(api: OfficeStudio, input: SheetClipboardCommandInput, target: SheetClipboardLocation): boolean {
  const workbook = api.getWorkbookModel(target.unitId)
  if (!workbook?.sheets.some(sheet => sheet.id === target.sheetId)) return false
  const history = api.editor.history.captureSavepoint(target.unitId)
  if (input.expectedRevision !== undefined && input.expectedRevision !== api.getWorkbookRevision(target.unitId)
    || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== history.generation) return false
  if (input.host && (input.host.unitId !== target.unitId || input.host.sheetId !== target.sheetId
    || api.editor.state.activeKind !== 'workbook' || api.activeWorkbookId !== input.host.unitId || workbook.activeSheetId !== input.host.sheetId)) return false
  return true
}

function pasteSource(api: OfficeStudio, input: SheetClipboardCommandInput, inWorker = false): SheetClipboardSnapshot | string | undefined {
  const supplied = input.text !== undefined || input.html !== undefined
  if (!supplied) return api.sheetClipboard.getClipboard(input.clipboardId)
  const token = input.html && sheetClipboardIdFromHtml(input.html)
  if (token && (input.clipboardId === undefined || input.clipboardId === token)) {
    const cached = api.sheetClipboard.getClipboard(token)
    if (cached) return cached
  }
  if (inWorker && !input.html && input.text) return input.text
  return input.html ? parseSheetClipboardHtml(input.html, input.clipboardId, api.regionalSettings.region.value) ?? parseSheetClipboardText(input.text ?? '')
    : parseSheetClipboardText(input.text ?? '')
}

function workbookResources(workbook: WorkbookModel): SheetClipboardWorkbookResources {
  return cloneSheetClipboardWorkbookResources(workbook, true)
}
function restoreRecentOriginals(current: WorkbookModel, recent: SheetClipboardRecentPaste): WorkbookModel {
  const workbook = cloneModel(current), originals = new Map(recent.originalSheets.map(sheet => [sheet.id, sheet]))
  const added = new Set(recent.addedSheetIds)
  if (workbook.sheets.some(sheet => added.has(sheet.id) && !isSheetClipboardObjectDataSheet(sheet, recent.clipboard.id))) {
    throw new Error('上一次粘贴新增的数据工作表已更改。')
  }
  workbook.sheets = workbook.sheets.filter(sheet => !added.has(sheet.id)).map(sheet => originals.has(sheet.id) ? cloneModel(originals.get(sheet.id)!) : sheet)
  if (recent.metadataChanged) {
    if (recent.originalMetadata === undefined) delete workbook.metadata
    else workbook.metadata = cloneModel(recent.originalMetadata)
  }
  if (recent.originalResources) for (const key of SHEET_CLIPBOARD_WORKBOOK_RESOURCE_KEYS) {
    const value = recent.originalResources[key]
    if (value === undefined) delete workbook[key]
    else Object.assign(workbook, { [key]: cloneModel(value) })
  }
  if (recent.stylesChanged) {
    if (recent.originalStyles === undefined) delete workbook.styles
    else workbook.styles = cloneModel(recent.originalStyles)
  }
  return copyWorkbookFormulaClock(current, workbook)
}

/** A portable clipboard cannot authorize a live source, even if it claims an open workbook ID. */
export function requireSheetClipboardLinkSource(api: OfficeStudio, destinationId: string, snapshot: SheetClipboardSnapshot): WorkbookModel {
  const source = snapshot.source
  if (!source || snapshot.copyType !== SheetCopyTypes.Copy || snapshot.formulaOnly || snapshot.externalFormat || snapshot.portable || api.sheetClipboard.clipboard?.id !== snapshot.id) {
    throw new Error('只能链接本工作台中普通复制的单元格。')
  }
  const workbook = api.getWorkbookModel(source.unitId), sheet = workbook?.sheets.find(sheet => sheet.id === source.sheetId)
  if (!workbook || !sheet || sheet.name !== source.sheetName) throw new Error('源工作簿或工作表已关闭或改名，请重新复制。')
  // Copy values may survive closing a workbook. A live Paste Link must not
  // silently bind them to another lifetime that happens to reuse its IDs.
  if (source.historyGeneration !== undefined && source.historyGeneration !== api.editor.history.captureSavepoint(source.unitId).generation)
    throw new Error('源工作簿已关闭或重新打开，请重新复制后粘贴链接。')
  api.assertCanCopyContent(source.unitId)
  api.assertCanViewRange(source.unitId, source.sheetId, source.range)
  if (source.unitId !== destinationId) {
    const name = sheetClipboardLinkTargetName(workbook.name).toLowerCase()
    for (const unitId of api.getWorkbookIds()) {
      if (unitId === source.unitId) continue
      const other = api.getWorkbookModel(unitId)
      if (!other) continue
      let otherName: string
      try { otherName = sheetClipboardLinkTargetName(other.name).toLowerCase() } catch { continue }
      if (name === otherName) throw new Error('已打开同名工作簿，请先为源工作簿设置唯一文件名。')
    }
  }
  return workbook
}

function pasteSelection(api: OfficeStudio, input: SheetClipboardCommandInput, target: SheetClipboardLocation, ranges: readonly CellRange[]):
  { sheetId: string; before: ApiSheetSelection; after: ApiSheetSelection } | undefined {
  const current = api.getSelectionState(target.unitId, target.sheetId), active = current?.ranges[current.activeRangeIndex]
  if (!current || !active || api.editor.state.activeKind !== 'workbook' || api.activeWorkbookId !== target.unitId
    || api.getWorkbookModel(target.unitId)?.activeSheetId !== target.sheetId) return undefined
  // A user may navigate while the browser clipboard is being read. Preserve that newer full selection.
  const requested = input.range !== undefined ? commandRange(input.range) : input.target ? commandRange(input.target.range) : target.range
  if (input.host && !sheetRangesEqual(commandRange(active), requested)) return undefined
  const pasted = ranges.map(range => ({ unitId: target.unitId, sheetId: target.sheetId, startRow: range.startRow, endRow: range.endRow,
    startColumn: range.startCol, endColumn: range.endCol }))
  return pasted.length ? { sheetId: target.sheetId, before: current, after: { ranges: pasted, activeRangeIndex: pasted.length - 1,
    primary: { row: pasted.at(-1)!.startRow, column: pasted.at(-1)!.startColumn } } } : undefined
}

type SheetClipboardCommandResult = SheetClipboardCopyResult | SheetClipboardPasteResult | boolean
function* runClipboard(api: OfficeStudio, id: string, input: SheetClipboardCommandInput,
  compute?: OfficeComputeClient, asynchronous = false): Generator<Promise<SheetRangePlanOutcome | boolean>, SheetClipboardCommandResult, SheetRangePlanOutcome | boolean> {
    const action = resolveSheetClipboardCommand(id)!
    if (action.action === 'cancel-copy') { api.sheetClipboard.cancelCopyMark(); return true }
    const recent = action.action === 'optional-paste' ? api.sheetClipboard.getRecentPaste() : undefined
    const target = action.action === 'optional-paste' ? recent?.target : locationFor(api, input)
    const copying = action.action === 'copy' || action.action === 'cut'
    if (!target || !currentTarget(api, input, target)) return copying ? copyFailure() : failure(action.action === 'optional-paste' ? 'stale-paste' : 'stale-target')
    api.assertCanViewWorksheet(target.unitId, target.sheetId)
    if (copying) api.assertCanCopyContent(target.unitId)
    const current = api.getWorkbookModel(target.unitId)!, baseRevision = api.getWorkbookRevision(target.unitId)
    const baseSavepoint = api.editor.history.captureSavepoint(target.unitId), clipboardGeneration = api.sheetClipboard.clipboardGeneration
    const userId = api.currentUserId, region = api.regionalSettings.region.value, navigation = api.workbenchNavigationGeneration
    let embeddedCapture: ReturnType<typeof captureOfficeEmbedSnapshot> | undefined
    let assertLinkSource: (() => void) | undefined
    let assertClipboardSources: (() => void) | undefined
    if (compute || asynchronous) input = { ...input, expectedRevision: input.expectedRevision ?? baseRevision,
      expectedHistoryGeneration: input.expectedHistoryGeneration ?? baseSavepoint.generation }
    const assertCurrent = () => {
      if (input.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '剪贴板操作已取消')
      if (api.isDisposed || api.getWorkbookModel(target.unitId) !== current || api.getWorkbookRevision(target.unitId) !== baseRevision
        || api.currentUserId !== userId || api.regionalSettings.region.value !== region || !currentTarget(api, input, target)
        || api.editor.history.captureSavepoint(target.unitId).generation !== baseSavepoint.generation
        || api.sheetClipboard.clipboardGeneration !== clipboardGeneration || input.host && api.workbenchNavigationGeneration !== navigation) {
        throw new ComputeError('COMPUTE_STALE_RESULT', '剪贴板的内容、历史、宿主、区域或权限上下文已更改')
      }
      api.assertCanViewWorksheet(target.unitId, target.sheetId)
      if (copying) api.assertCanCopyContent(target.unitId)
      if (embeddedCapture && !embeddedCapture.isCurrent()) throw new ComputeError('COMPUTE_STALE_RESULT', '嵌入文档的内容、历史或权限已更改')
      assertLinkSource?.()
      assertClipboardSources?.()
    }
    const area = (range: CellRange) => (range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1)
    const workerContext = { ...input, compute: compute!, revision: baseRevision, userId, region, assertCurrent,
      visitedCells: area(target.range), maxNewCells: 0 }
    if (copying && input.imageIds) return copySheetImageObjects(api, input, target, action.action === 'cut')
    if (copying) {
      let clipboard: SheetClipboardSnapshot, content: { plain: string; html: string }
      if (compute) {
        const outcome = (yield planSheetRangeInWorker(current, { operation: 'copy', target, id: crypto.randomUUID(),
          copyType: action.action === 'cut' ? 'cut' : 'copy', formulaOnly: !!action.formulaOnly, historyGeneration: baseSavepoint.generation }, workerContext)) as SheetRangePlanOutcome
        assertCurrent()
        if (!outcome.clipboard || !outcome.details.copy) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '复制结果缺少作者快照')
        clipboard = outcome.clipboard; content = outcome.details.copy
      } else {
        clipboard = captureSheetClipboard(current, target, { copyType: action.action === 'cut' ? 'cut' : 'copy', formulaOnly: !!action.formulaOnly,
          revision: baseRevision, historyGeneration: baseSavepoint.generation, userId })
        content = { plain: '', html: '' }
      }
      const objectReads = [...clipboard.objectData ?? [], ...clipboard.objectFormulas?.reads ?? [], ...(clipboard.pivotDependencies
        ? clipboardPivotDependencyReads(current, clipboard.pivotDependencies) : []), ...nativeCellMetadataCopyReads(current, clipboard.nativeCellMetadata, clipboard.nativeCellMetadataRetainedSources)]
      assertClipboardSources = () => {
        if (clipboard.source) api.assertCanViewRange(target.unitId, target.sheetId, clipboard.source.range)
        assertNativeCellMetadataCopyAccess(current, clipboard.nativeCellMetadata, userId, clipboard.nativeCellMetadataRetainedSources)
        for (const sheetId of clipboard.objectFormulas?.readSheets ?? []) api.assertCanViewWorksheet(target.unitId, sheetId)
        for (const { sheetId, range } of objectReads) {
          api.assertCanViewWorksheet(target.unitId, sheetId)
          api.assertCanViewRange(target.unitId, sheetId, range)
        }
      }
      assertCurrent()
      let serializationChanged = false
      const embeddingIds = new Set(clipboard.embeddings?.flatMap(entry => {
        const anchor = readOfficeEmbeddedSheetDrawing(entry.shape.metadata); return anchor ? [anchor.embeddingId] : []
      }))
      if (embeddingIds.size) {
        const ids = embeddingIds
        embeddedCapture = captureOfficeEmbedSnapshot(api, current, 'copy', ids)
        for (const entry of clipboard.embeddings ?? []) {
          const anchor = entry.descriptor && officeEmbedStoredAnchor(embeddedCapture.model, entry.descriptor)
          if (anchor) (entry.shape.metadata ??= {})[OFFICE_EMBEDDED_SHEET_DRAWING] = cloneModel(anchor)
        }
        assertCurrent(); serializationChanged = true
      }
      if (sheetClipboardOleNeedsPreparation(clipboard)) {
        if (!asynchronous) throw new OfficeOleError('OLE_ASYNC_REQUIRED', '此选区含持久附件引用，请使用异步复制命令。')
        yield prepareSheetClipboardOle(clipboard, officeOleClipboardIo(api, target.unitId, assertCurrent), input.signal, assertCurrent)
        assertCurrent(); serializationChanged = true
      }
      if (compute && serializationChanged) {
        const outcome = (yield planSheetRangeInWorker(current, { operation: 'copy', target, id: clipboard.id, copyType: clipboard.copyType,
          formulaOnly: clipboard.formulaOnly, historyGeneration: baseSavepoint.generation, serializationOnly: true },
        { ...workerContext, visitedCells: clipboard.rows.length * clipboard.columns.length }, clipboard)) as SheetRangePlanOutcome
        assertCurrent()
        if (!outcome.clipboard || !outcome.details.copy) return copyFailure()
        clipboard = outcome.clipboard; content = outcome.details.copy
      }
      if (!compute) content = sheetClipboardContent(clipboard)
      if (!currentTarget(api, input, target) || api.getWorkbookRevision(target.unitId) !== baseRevision) return copyFailure()
      assertCurrent()
      const before = sheetClipboardChangeEvent(api, target, content)
      api.events.emit('BeforeClipboardChange', before)
      if (before.cancel) return copyFailure()
      assertCurrent()
      api.sheetClipboard.setClipboard(clipboard)
      api.publishObserverEvent('ClipboardChanged', () => sheetClipboardChangeEvent(api, target, content))
      return { accepted: true, clipboard, ...content }
    }
    if (recent && (recent.target.unitId !== target.unitId || recent.target.sheetId !== target.sheetId
      || recent.contentRevision !== baseRevision || !api.editor.history.canAmend(target.unitId, recent.savepoint)
      || input.clipboardId !== undefined && input.clipboardId !== recent.clipboard.id
      || input.unitId !== undefined && input.unitId !== target.unitId || (input.sheetId ?? input.subUnitId) !== undefined
      && (input.sheetId ?? input.subUnitId) !== target.sheetId)) return failure('stale-paste')
    const supplied = input.text !== undefined || input.html !== undefined, objectToken = input.html ? sheetImageObjectClipboardIdFromHtml(input.html) : undefined
    const eventContent = { text: input.text, html: input.html }
    if (!supplied && (api.events.hasListeners('BeforeClipboardPaste') || api.events.hasListeners('ClipboardPasted'))) {
      const source = api.sheetClipboard.getClipboard(input.clipboardId)
      const content = source ? sheetClipboardContent(source) : undefined
      eventContent.text = content?.plain; eventContent.html = content?.html
    }
    const beforePaste = sheetClipboardPasteEvent(api, target, eventContent)
    api.events.emit('BeforeClipboardPaste', beforePaste)
    if (beforePaste.cancel) return { accepted: false, changed: false, ranges: [], issues: [] }
    assertCurrent()
    const publishPaste = () => api.publishObserverEvent('ClipboardPasted', () => sheetClipboardPasteEvent(api, target, eventContent))
    const imageClipboard = action.action === 'paste' && (!supplied || objectToken && (input.clipboardId === undefined || input.clipboardId === objectToken))
      ? api.sheetClipboard.getImageClipboard(supplied ? objectToken : input.clipboardId)
        ?? (input.html ? sheetImageObjectClipboardFromHtml(input.html) : undefined) : undefined
    if (imageClipboard) {
      const mode = sheetClipboardPasteMode(input.mode, input.value, action.mode, input.type)
      const result = mode === SheetPasteModes.All || mode === SheetPasteModes.ExceptBorders ? pasteSheetImageObjects(api, input, target, imageClipboard) : failure('empty-clipboard')
      if (result.accepted) publishPaste()
      return result
    }
    let clipboard = recent?.clipboard ?? pasteSource(api, input, !!compute)
    if (!clipboard) return failure('empty-clipboard')
    let mode = sheetClipboardPasteMode(input.mode, input.value, action.mode, input.type)
    if (typeof clipboard !== 'string' && clipboard.formulaOnly && mode === SheetPasteModes.All) mode = 'formulas'
    if (typeof clipboard !== 'string' && clipboard.copyType === SheetCopyTypes.Cut && clipboard.source?.unitId !== target.unitId && mode === SheetPasteModes.All && !recent) {
      const result = yield* runCrossWorkbookCut(api, current, target, clipboard, input, assertCurrent,
        ranges => pasteSelection(api, input, target, ranges), compute)
      if (result.accepted) publishPaste()
      return result
    }
    let linkSourceName: string | undefined
    if (mode === SheetPasteModes.Link) {
      if (typeof clipboard === 'string' || supplied && (!input.html || sheetClipboardIdFromHtml(input.html) !== clipboard.id)) return failure('empty-clipboard')
      const owned = api.sheetClipboard.getClipboard(clipboard.id)
      if (!owned) return failure('empty-clipboard')
      clipboard = owned
      const source = requireSheetClipboardLinkSource(api, target.unitId, owned), sourceId = source.id!
      if (sourceId !== target.unitId) linkSourceName = source.name
      const permissionGeneration = api.getWorkbookProtectionPermissionGeneration(sourceId)
      assertLinkSource = () => {
        if (requireSheetClipboardLinkSource(api, target.unitId, owned) !== source
          || permissionGeneration !== api.getWorkbookProtectionPermissionGeneration(sourceId)) throw new Error('粘贴期间源工作簿内容或权限已改变。')
      }
    }
    const original = recent ? restoreRecentOriginals(current, recent) : current
    const removedSheets = new Set(recent?.addedSheetIds)
    let addedSheets = new Set<string>()
    let plan: SheetClipboardPastePlan, candidate: WorkbookModel, affected: Record<string, CellRange[]>
    let workerPaste: SheetRangePlanOutcome['details']['paste']
    if (compute) {
      const maximumRows = Math.max(typeof clipboard === 'string' ? 1 : clipboard.rows.length, target.range.endRow - target.range.startRow + 1)
      const maximumColumns = Math.max(typeof clipboard === 'string' ? 1 : clipboard.columns.length, target.range.endCol - target.range.startCol + 1)
      const dependenciesClipboard = typeof clipboard !== 'string' && (mode === SheetPasteModes.All || mode === SheetPasteModes.ExceptBorders)
        && (clipboard.portable || clipboard.source?.unitId !== target.unitId
          || clipboard.source?.historyGeneration !== undefined && clipboard.source.historyGeneration !== baseSavepoint.generation) ? clipboard : undefined
      const objectCapacity = dependenciesClipboard ? clipboardFormulaSourceCapacity(dependenciesClipboard) : { sheets: 0, cells: 0 }
      const counts = clipboardPivotDependencyCounts(dependenciesClipboard?.pivotDependencies)
      const copies = typeof clipboard === 'string' ? 0
        : Math.floor(maximumRows / clipboard.rows.length) * Math.floor(maximumColumns / clipboard.columns.length)
      const maxNewCells = maximumRows * maximumColumns + objectCapacity.cells + counts.cells * copies
      const outcome = (yield planSheetRangeInWorker(original, { operation: 'paste', target, mode,
        sourceHistoryGeneration: baseSavepoint.generation, validateRestoration: !!recent, ...(linkSourceName ? { linkSourceName } : {}) },
      { ...workerContext, visitedCells: maxNewCells, maxNewCells }, clipboard, recent ? current : undefined)) as SheetRangePlanOutcome
      assertCurrent(); workerPaste = outcome.details.paste
      if (!workerPaste) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '粘贴结果缺少原子候选')
      if (typeof clipboard === 'string') { if (!outcome.clipboard) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', 'TSV 粘贴缺少源快照'); clipboard = outcome.clipboard }
      candidate = outcome.workbook; affected = workerPaste.affectedRanges
      if (workerPaste.result.accepted) {
        const existing = new Set(original.sheets.map(sheet => sheet.id)), added = candidate.sheets.filter(sheet => !existing.has(sheet.id))
        const clipboardId = clipboard.id
        if (added.length > objectCapacity.sheets + copies * counts.sheets
          || added.some(sheet => !isSheetClipboardObjectDataSheet(sheet, clipboardId))) {
          throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '粘贴结果包含未知的数据工作表')
        }
        addedSheets = new Set(added.map(sheet => sheet.id))
        assertSheetClipboardStructureEditable(current, candidate, addedSheets, removedSheets)
      }
      plan = { sheetChanges: [], metadataChanged: workerPaste.metadataChanged, result: workerPaste.result,
        ...(workerPaste.resourcesChanged ? { workbookResources: workbookResources(candidate) } : {}) }
    } else {
      if (typeof clipboard === 'string') throw new TypeError('同步粘贴不能接收未解析的 Worker 源。')
      plan = createSheetClipboardPastePlan(original, target, clipboard, mode, { userId, region, sourceHistoryGeneration: baseSavepoint.generation, linkSourceName })
      candidate = cloneModel(original)
      if (plan.result.accepted) applySheetClipboardPastePlan(candidate, plan)
      addedSheets = new Set(plan.addedSheets?.map(sheet => sheet.id))
      affected = plan.result.accepted ? assertSheetClipboardWorkbookChangesEditable(current, candidate, userId, addedSheets, removedSheets) : {}
    }
    if (!plan.result.accepted) return cloneModel(plan.result)
    for (const [sheetId, ranges] of Object.entries(affected)) {
      api.assertCanViewWorksheet(target.unitId, sheetId); api.assertCanEditWorksheet(target.unitId, sheetId)
      for (const range of ranges) { api.assertCanViewRange(target.unitId, sheetId, range); api.assertCanEditRange(target.unitId, sheetId, range) }
    }
    if (recent && !compute) {
      const validations = current.sheets.filter(sheet => !removedSheets.has(sheet.id)).map(sheet => validateSheetRangeChangedValues(sheet, candidate, sheet.id,
        { userId: api.currentUserId, region: api.regionalSettings.region.value }))
      const issues = [...new Map([...plan.result.issues, ...validations.flatMap(result => result.issues)]
        .map(issue => [JSON.stringify(issue), issue])).values()]
      if (validations.some(result => result.blocked)) return { accepted: false, changed: false, reason: 'validation', ranges: cloneModel(plan.result.ranges), issues }
      plan.result.issues = issues
    }
    assertCurrent()
    const differs = compute ? plan.result.changed : !equivalentSheetClipboardWorkbooks(current, candidate)
    if (!differs) {
      if (recent) api.sheetClipboard.setRecentPaste({ ...recent, mode, ranges: cloneModel(plan.result.ranges) })
      if (clipboard.copyType === SheetCopyTypes.Cut) api.sheetClipboard.consumeCut(clipboard.id)
      publishPaste()
      return { ...cloneModel(plan.result), changed: false }
    }
    const originals = new Map((recent?.originalSheets ?? []).map(sheet => [sheet.id, cloneModel(sheet)]))
    for (const sheet of original.sheets) if (!originals.has(sheet.id) && (workerPaste ? workerPaste.originalSheetIds.includes(sheet.id)
      : !equivalentModelData(sheet, candidate.sheets.find(changed => changed.id === sheet.id)))) originals.set(sheet.id, cloneModel(sheet))
    const originalMetadata = recent ? recent.originalMetadata : original.metadata
    let committed: HistorySavepoint | undefined
    const selection = pasteSelection(api, input, target, plan.result.ranges)
    const mutate = (draft: WorkbookModel) => {
      assertCurrent()
      for (const key of ['metadata', ...SHEET_CLIPBOARD_WORKBOOK_RESOURCE_KEYS, 'styles'] as const) if (!Object.hasOwn(candidate, key)) delete draft[key]
      Object.assign(draft, cloneModel(candidate))
    }
    const commitOptions: WorkbookCommitOptions = {
      expectedRevision: baseRevision, expectedHistoryGeneration: baseSavepoint.generation, amend: recent?.savepoint,
      assertCurrent, signal: input.signal, timeoutMs: input.timeoutMs, onFormulaProgress: input.onProgress, onPivotProgress: input.onProgress,
      preserveStyleInheritance: true,
      selections: selection, prepareView: draft => { toExcelWorkbookView(draft) }, onHistoryCommitted: savepoint => { committed = savepoint },
    }
    const changed = compute ? (yield api.commitWorkbookAsync(target.unitId, '粘贴', mutate, commitOptions)) as boolean
      : api.commitWorkbook(target.unitId, '粘贴', mutate, commitOptions)
    if (changed && committed && api.getWorkbookRevision(target.unitId) === baseRevision + 1
      && api.editor.history.canAmend(target.unitId, committed) && api.sheetClipboard.clipboardGeneration === clipboardGeneration) {
      api.sheetClipboard.setRecentPaste({ clipboard, target: cloneModel(target), ranges: cloneModel(plan.result.ranges), mode, originalSheets: [...originals.values()],
        ...(addedSheets.size ? { addedSheetIds: [...addedSheets] } : {}),
        originalMetadata: originalMetadata === undefined ? undefined : cloneModel(originalMetadata), metadataChanged: !!recent?.metadataChanged || plan.metadataChanged,
        originalResources: recent?.originalResources ?? (plan.workbookResources ? workbookResources(original) : undefined),
        originalStyles: recent ? recent.originalStyles : original.styles === undefined ? undefined : cloneModel(original.styles),
        stylesChanged: !!recent?.stylesChanged || (workerPaste ? workerPaste.stylesChanged : JSON.stringify(original.styles) !== JSON.stringify(candidate.styles)),
        savepoint: committed, contentRevision: baseRevision + 1 })
    }
    if (changed && clipboard.copyType === SheetCopyTypes.Cut) api.sheetClipboard.consumeCut(clipboard.id)
    if (changed) {
      for (const sheet of candidate.sheets) {
        const before = current.sheets.find(item => item.id === sheet.id)
        if (!before) continue
        const valueRanges = workerPaste ? workerPaste.valueRanges[sheet.id] ?? [] : sheetClipboardChangedValueRanges(before, sheet)
        if (valueRanges.length) api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: target.unitId, sheetId: sheet.id,
          ranges: valueRanges.map(range => ({ unitId: target.unitId, sheetId: sheet.id,
            startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol })) }))
      }
      for (const sheet of candidate.sheets) {
        const before = current.sheets.find(item => item.id === sheet.id)
        if (!before) continue
        const ranges = workerPaste ? workerPaste.columnWidthRanges[sheet.id] ?? [] : sheetClipboardChangedColumnWidthRanges(before, sheet)
        if (ranges.length) api.publishObserverEvent('SheetDimensionsChanged', () => ({ workbookId: target.unitId, sheetId: sheet.id,
          axis: 'column', automatic: false, ranges: ranges.map(range => ({ unitId: target.unitId, sheetId: sheet.id,
            startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol })) }))
      }
    }
    publishPaste()
    return { ...cloneModel(plan.result), changed }
}

/** All clipboard callers share model planning, permissions and one content-history transaction. */
export function registerSheetClipboardCommands(api: OfficeStudio, compute?: OfficeComputeClient): Disposable {
  const registrations = SHEET_CLIPBOARD_COMMAND_IDS.map(id => api.registerCommand<unknown, SheetClipboardCommandResult>(id, params => {
    const completed = runClipboard(api, id, parseSheetClipboardCommandInput(params)).next()
    if (!completed.done) throw new Error('同步剪贴板意外返回异步计划。')
    return completed.value
  }))
  for (const id of SHEET_CLIPBOARD_COMMAND_IDS) registrations.push(api.registerCommand<unknown, SheetClipboardCommandResult>(`${id}-async`, async params => {
    const iterator = runClipboard(api, id, parseSheetClipboardCommandInput(params), compute, true)
    try {
      let step = iterator.next()
      while (!step.done) step = iterator.next(await step.value)
      return step.value
    } finally { iterator.return?.(undefined as never) }
  }, { asynchronous: true }))
  for (const [action, id] of Object.entries(SHEET_IMAGE_OBJECT_COMMANDS)) registrations.push(api.registerCommand<unknown, SheetClipboardCopyResult | SheetClipboardPasteResult>(id, params => {
    const input = parseSheetClipboardCommandInput(params)
    if (action !== 'paste' && !input.imageIds?.length) throw new TypeError('请提供要复制或剪切的图片身份。')
    return api.executeCommandSync(`sheet.command.${action}`, input)
  }))
  return { dispose: () => registrations.forEach(registration => registration.dispose()) }
}
