import { readChartSheet } from '../../features/charts/chart-sheet-model.ts'
import { computed, nextTick, onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { CellRange } from '../../domain/model.ts'
import { sheetDataQuery } from '../../api/sheet-data-query.ts'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import { SHEET_XML_IMPORT_COMMANDS, bindSheetXmlImportRuntime, type SheetXmlImportInput } from '../../api/sheet-xml-import-commands.ts'
import { registerSheetXmlImportEditor } from '../../api/sheet-xml-import-editors.ts'
import { sheetRangesEqual } from '../../features/sheet-workbench/sheet-range-command.ts'
import { readSheetTextImportSource, type SheetTextImportPreview } from '../../features/sheet-workbench/sheet-text-import.ts'
import { SHEET_XML_IMPORT_MAX_BYTES, type SheetXmlDateOrder, type SheetXmlImportResult } from '../../features/sheet-workbench/sheet-xml-import.ts'
import { createComputeDeadline } from '../../compute/deadline.ts'

interface State { studio?: OfficeStudio; unitId?: string; sheetId: string; userId: string; active: boolean; blocked: boolean; ranges: CellRange[] }
export interface SheetXmlImportRequest { range: CellRange; text?: string; newWorksheet?: boolean; name?: string; dateOrder?: SheetXmlDateOrder }
export interface SheetXmlImportDraft extends SheetXmlImportRequest { source: Blob | string; sourceType: 'file' | 'url' | 'text'; encoding: string }
interface Owner extends SheetXmlImportRequest { studio: OfficeStudio; unitId: string; sheetId: string; userId: string; revision: number; selection: CellRange; current(): void }
export function useSheetXmlImport(options: { state(): State; refresh(studio: OfficeStudio, unitId: string, current: () => boolean): void; focus(): void; notify(message: string): void }) {
  const request = shallowRef<Owner>(), preview = shallowRef<SheetTextImportPreview>(), busy = ref(false), progress = ref(0)
  let controller: AbortController | undefined, generation = 0, prepared: SheetXmlImportInput | undefined
  const sameDocument = (owner: Owner) => { const state = options.state(); return state.studio === owner.studio && state.unitId === owner.unitId && state.userId === owner.userId && state.active }
  const hostCurrent = (owner: Owner) => { const state = options.state(); return sameDocument(owner) && state.sheetId === owner.sheetId && !state.blocked
    && state.ranges.length === 1 && !!state.ranges[0] && sheetRangesEqual(state.ranges[0], owner.selection) }
  const invalidate = () => { generation++; controller?.abort(); controller = undefined; prepared = undefined; preview.value = undefined; busy.value = false; progress.value = 0 }
  const close = (restore = true) => { const owner = request.value; invalidate(); request.value = undefined
    if (restore && owner && hostCurrent(owner)) void nextTick(() => { if (hostCurrent(owner)) options.focus() }) }
  const canOpen = computed(() => {
    const state = options.state()
    if (!state.studio || !state.unitId || !state.active || state.blocked || state.ranges.length !== 1 || !state.ranges[0] || busy.value) return false
    try { sheetDataQuery(state.studio, state.unitId, state.sheetId); return true } catch { return false }
  })
  const editable = computed(() => { const owner = request.value; if (!owner || !hostCurrent(owner)) return false; try { owner.current(); return true } catch { return false } })
  const open = () => {
    const state = options.state(), selected = state.ranges[0]
    if (!state.studio || !state.unitId || !selected || !canOpen.value || request.value) return false
    // A protected current sheet can still use the new-worksheet destination.
    let newWorksheet = false
    try { state.studio.assertCanEditWorksheet(state.unitId, state.sheetId); state.studio.assertCanEditRange(state.unitId, state.sheetId, selected) }
    catch { newWorksheet = true }
    const sheet = state.studio.getWorkbookModel(state.unitId)?.sheets.find(sheet => sheet.id === state.sheetId)
    if (sheet && readChartSheet(sheet)) newWorksheet = true
    return state.studio.executeCommandSync(SHEET_XML_IMPORT_COMMANDS.open, { unitId: state.unitId, sheetId: state.sheetId, newWorksheet,
      range: { startRow: selected.startRow, endRow: selected.startRow, startCol: selected.startCol, endCol: selected.startCol } })
  }
  watch([() => options.state().studio, () => options.state().unitId] as const, ([studio, unitId], _old, cleanup) => {
    if (!studio || !unitId) return
    const registration = registerSheetXmlImportEditor(studio, unitId, { open: input => {
      const state = options.state(), selection = state.ranges[0]
      if (!canOpen.value || request.value || !selection || input.unitId !== unitId || input.sheetId !== state.sheetId) return false
      const query = sheetDataQuery(studio, unitId, state.sheetId), revision = studio.getWorkbookRevision(unitId)
      if (input.expectedRevision !== undefined && input.expectedRevision !== revision) return false
      const owner: Owner = { studio, unitId, sheetId: state.sheetId, userId: state.userId, revision, selection: { ...selection },
        range: { ...input.range }, text: input.text, newWorksheet: input.newWorksheet, name: input.name, dateOrder: input.dateOrder,
        current: () => { if (!hostCurrent(owner)) throw new Error('XML 导入的文档、选区或输入状态已改变。')
          query.access.assertCurrent?.(); studio.assertCanViewWorksheet(unitId, state.sheetId); query.access.assertCurrent?.() } }
      owner.current(); request.value = owner; invalidate(); return true
    }, release: () => close(false) })
    cleanup(registration.dispose)
  }, { immediate: true, flush: 'sync' })
  // Observe the owner too: opening and retiring within one tick can leave editable false.
  watch([request, editable, busy], ([_request, valid, working]) => { if (request.value && !valid && (!working || !hostCurrent(request.value))) close(false) }, { flush: 'post' })
  async function load(draft: SheetXmlImportDraft) {
    const owner = request.value
    if (!owner || busy.value || !editable.value) return
    invalidate(); const turn = generation, abort = new AbortController(); controller = abort; busy.value = true
    const current = () => { abort.signal.throwIfAborted(); if (generation !== turn || request.value !== owner) throw new Error('XML 预览已取消。'); owner.current() }
    try {
      current(); const deadline = createComputeDeadline()
      if (draft.source instanceof Blob && draft.source.size > SHEET_XML_IMPORT_MAX_BYTES) throw new RangeError('XML 文件超过 16 MiB。')
      const text = draft.sourceType === 'text' ? String(draft.source)
        : await readSheetTextImportSource(draft.source, { encoding: draft.encoding, signal: abort.signal, timeoutMs: deadline.remainingMs(), maxBytes: SHEET_XML_IMPORT_MAX_BYTES, assertCurrent: current })
      current()
      const input: SheetXmlImportInput = { text, range: { ...draft.range }, newWorksheet: draft.newWorksheet, name: draft.name, dateOrder: draft.dateOrder,
        unitId: owner.unitId, sheetId: owner.sheetId, expectedRevision: owner.revision }
      bindWorkbookCommandGuard(bindSheetXmlImportRuntime(input, { signal: abort.signal, timeoutMs: deadline.remainingMs(), onProgress: event => {
        if (turn === generation) progress.value = ({ loading: 10, reading: 20, parsing: 45, normalizing: 80, ready: 100 })[event.stage]
      } }), current)
      const result = await owner.studio.executeCommand<typeof input, SheetTextImportPreview | false>(SHEET_XML_IMPORT_COMMANDS.preview, input)
      current(); if (result) { prepared = input; preview.value = result }
    } catch (error) { if (turn === generation && !abort.signal.aborted) options.notify(error instanceof Error ? error.message : 'XML 预览失败。') }
    finally { if (turn === generation) { busy.value = false; controller = undefined } }
  }
  async function submit(allowOverwrite: boolean) {
    const owner = request.value, source = prepared
    if (!owner || !source || busy.value || !editable.value || !preview.value) return
    const turn = ++generation, abort = new AbortController(); controller = abort; busy.value = true
    const current = () => { abort.signal.throwIfAborted(); if (turn !== generation || request.value !== owner) throw new Error('XML 导入已取消。'); owner.current() }
    try {
      const input = bindWorkbookCommandGuard(bindSheetXmlImportRuntime({ ...source, allowOverwrite }, { signal: abort.signal }), current)
      const result = await owner.studio.executeCommand<typeof input, SheetXmlImportResult | false>(SHEET_XML_IMPORT_COMMANDS.apply, input)
      if (result === false || !sameDocument(owner)) return
      close(false); options.refresh(owner.studio, owner.unitId, () => sameDocument(owner))
      void nextTick(() => { if (sameDocument(owner)) options.focus() })
    } catch (error) { if (turn === generation && !abort.signal.aborted) options.notify(error instanceof Error ? error.message : 'XML 导入失败。') }
    finally { if (turn === generation) { busy.value = false; controller = undefined } }
  }
  onBeforeUnmount(() => close(false))
  return { request, preview, busy, progress, canOpen, editable, open, close, invalidate, load, submit }
}
