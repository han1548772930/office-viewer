import { readChartSheet } from '../../features/charts/chart-sheet-model.ts'
import { computed, nextTick, onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { CellRange } from '../../domain/model.ts'
import { sheetDataQuery } from '../../api/sheet-data-query.ts'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import { SHEET_TEXT_IMPORT_COMMANDS, bindSheetTextImportRuntime, type SheetTextImportInput } from '../../api/sheet-text-import-commands.ts'
import { registerSheetTextImportEditor } from '../../api/sheet-text-import-editors.ts'
import { sheetRangesEqual } from '../../features/sheet-workbench/sheet-range-command.ts'
import { readSheetTextImportSource, type SheetTextImportPreview, type SheetTextImportResult } from '../../features/sheet-workbench/sheet-text-import.ts'
import { normalizeSheetTextToColumnsOptions, type SheetTextToColumnsOptions } from '../../features/sheet-workbench/sheet-text-to-columns.ts'
import { defaultLocale, getLocale } from '../../features/sheet-workbench/number-format-engine/locale.ts'
import { sheetNumberFormatLocale } from '../../features/sheet-workbench/number-format-render.ts'
import { createComputeDeadline } from '../../compute/deadline.ts'

interface State { studio?: OfficeStudio; unitId?: string; sheetId: string; userId: string; active: boolean; blocked: boolean; ranges: CellRange[] }
export interface SheetTextImportRequest { range: CellRange; decimalSeparator: string; groupSeparator: string; settings: SheetTextToColumnsOptions; text?: string }
export interface SheetTextImportDraft { source: Blob | string; sourceType: 'file' | 'url' | 'text'; encoding: string; range: CellRange; settings: SheetTextToColumnsOptions }
interface Owner extends SheetTextImportRequest { studio: OfficeStudio; unitId: string; sheetId: string; userId: string; revision: number; selection: CellRange; current(): void }
export function useSheetTextImport(options: { state(): State; refresh(studio: OfficeStudio, unitId: string, current: () => boolean): void; focus(): void; notify(message: string): void }) {
  const request = shallowRef<Owner>(), preview = shallowRef<SheetTextImportPreview>(), busy = ref(false), progress = ref(0)
  let controller: AbortController | undefined, generation = 0, prepared: SheetTextImportInput | undefined
  const hostCurrent = (owner: Owner) => {
    const state = options.state()
    return state.studio === owner.studio && state.unitId === owner.unitId && state.sheetId === owner.sheetId && state.userId === owner.userId
      && state.active && !state.blocked && state.ranges.length === 1 && !!state.ranges[0] && sheetRangesEqual(state.ranges[0], owner.selection)
  }
  const invalidate = () => { generation++; controller?.abort(); controller = undefined; prepared = undefined; preview.value = undefined; busy.value = false; progress.value = 0 }
  const close = (restore = true) => {
    const owner = request.value; invalidate(); request.value = undefined
    if (restore && owner && hostCurrent(owner)) void nextTick(() => { if (hostCurrent(owner)) options.focus() })
  }
  const canOpen = computed(() => {
    const state = options.state(), range = state.ranges[0]
    if (!state.studio || !state.unitId || !state.active || state.blocked || state.ranges.length !== 1 || !range || busy.value) return false
    try {
      const query = sheetDataQuery(state.studio, state.unitId, state.sheetId)
      state.studio.assertCanEditWorksheet(state.unitId, state.sheetId)
      state.studio.assertCanViewRange(state.unitId, state.sheetId, range); state.studio.assertCanEditRange(state.unitId, state.sheetId, range)
      return !readChartSheet(query.sheet)
    } catch { return false }
  })
  const editable = computed(() => { const owner = request.value; if (!owner || !hostCurrent(owner)) return false; try { owner.current(); return true } catch { return false } })
  const open = () => {
    const state = options.state(), selected = state.ranges[0]
    if (!state.studio || !state.unitId || !selected || !canOpen.value || request.value) return false
    return state.studio.executeCommandSync(SHEET_TEXT_IMPORT_COMMANDS.open, { unitId: state.unitId, sheetId: state.sheetId,
      range: { startRow: selected.startRow, endRow: selected.startRow, startCol: selected.startCol, endCol: selected.startCol } })
  }
  watch([() => options.state().studio, () => options.state().unitId] as const, ([studio, unitId], _old, cleanup) => {
    if (!studio || !unitId) return
    const registration = registerSheetTextImportEditor(studio, unitId, {
      open: input => {
        const state = options.state(), selection = state.ranges[0]
        if (!canOpen.value || request.value || !selection || input.unitId !== unitId || input.sheetId !== state.sheetId) return false
        const query = sheetDataQuery(studio, unitId, state.sheetId), revision = studio.getWorkbookRevision(unitId)
        if (input.expectedRevision !== undefined && input.expectedRevision !== revision) return false
        const locale = getLocale(sheetNumberFormatLocale(studio.regionalSettings.region.value)) ?? defaultLocale
        const owner: Owner = { studio, unitId, sheetId: state.sheetId, userId: state.userId, revision, selection: { ...selection }, range: { ...input.range },
          decimalSeparator: input.decimalSeparator ?? locale.decimal, groupSeparator: input.groupSeparator ?? locale.group,
          settings: normalizeSheetTextToColumnsOptions(input), text: input.text, current: () => {
            if (!hostCurrent(owner)) throw new Error('导入文本的文档、选区或输入状态已改变。')
            query.access.assertCurrent?.(); studio.assertCanEditWorksheet(unitId, state.sheetId); query.access.assertCurrent?.()
          } }
        owner.current(); request.value = owner; invalidate(); return true
      }, release: () => close(false),
    })
    cleanup(registration.dispose)
  }, { immediate: true, flush: 'sync' })
  // Observe the owner too: opening and retiring within one tick can leave editable false.
  watch([request, editable, busy], ([_request, valid, working]) => { if (request.value && !valid && (!working || !hostCurrent(request.value))) close(false) }, { flush: 'post' })
  async function load(draft: SheetTextImportDraft) {
    const owner = request.value
    if (!owner || busy.value || !editable.value) return
    invalidate(); const turn = generation, abort = new AbortController(); controller = abort; busy.value = true
    const current = () => { abort.signal.throwIfAborted(); if (generation !== turn || request.value !== owner) throw new Error('文本预览已取消。'); owner.current() }
    try {
      current()
      const deadline = createComputeDeadline()
      const text = draft.sourceType === 'text' ? String(draft.source)
        : await readSheetTextImportSource(draft.source, { encoding: draft.encoding, signal: abort.signal, timeoutMs: deadline.remainingMs(), assertCurrent: current })
      current()
      const input: SheetTextImportInput = { ...draft.settings, text, range: { ...draft.range }, unitId: owner.unitId, sheetId: owner.sheetId, expectedRevision: owner.revision }
      bindWorkbookCommandGuard(bindSheetTextImportRuntime(input, { signal: abort.signal, timeoutMs: deadline.remainingMs(), onProgress: event => { if (turn === generation) progress.value = event.ratio } }), current)
      const result = await owner.studio.executeCommand<typeof input, SheetTextImportPreview | false>(SHEET_TEXT_IMPORT_COMMANDS.preview, input)
      current()
      if (result) { prepared = input; preview.value = result }
    } catch (error) { if (turn === generation && !abort.signal.aborted) options.notify(error instanceof Error ? error.message : '文本预览失败。') }
    finally { if (turn === generation) { busy.value = false; controller = undefined } }
  }
  async function submit(allowOverwrite: boolean) {
    const owner = request.value, source = prepared
    if (!owner || !source || busy.value || !editable.value || !preview.value) return
    const turn = ++generation, abort = new AbortController(); controller = abort; busy.value = true; progress.value = 0
    const current = () => { abort.signal.throwIfAborted(); if (turn !== generation || request.value !== owner) throw new Error('文本导入已取消。'); owner.current() }
    try {
      const input = bindWorkbookCommandGuard(bindSheetTextImportRuntime({ ...source, allowOverwrite }, { signal: abort.signal,
        onProgress: event => { if (turn === generation) progress.value = event.ratio } }), current)
      const result = await owner.studio.executeCommand<typeof input, SheetTextImportResult | false>(SHEET_TEXT_IMPORT_COMMANDS.apply, input)
      if (turn !== generation || !hostCurrent(owner)) return
      if (result === false) return
      options.refresh(owner.studio, owner.unitId, () => hostCurrent(owner)); close()
    } catch (error) { if (turn === generation && !abort.signal.aborted) options.notify(error instanceof Error ? error.message : '文本导入失败。') }
    finally { if (turn === generation) { busy.value = false; controller = undefined } }
  }
  onBeforeUnmount(() => close(false))
  return { request, preview, busy, progress, canOpen, editable, open, close, invalidate, load, submit }
}
