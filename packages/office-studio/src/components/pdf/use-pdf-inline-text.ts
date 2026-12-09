import { computed, onScopeDispose, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { PDF_COMMANDS, type FPdf, type PdfContentObject } from '../../api/pdf-facade.ts'
import type { PdfStructuredContent } from '../../features/pdf/pdf-structured-content.ts'
import { nextPdfRecordId, normalizePdfStructuredContent } from '../../features/pdf/pdf-structured-content.ts'
import type { PdfContentRecordLayout } from '../../features/pdf/pdf-native-client.ts'
import { deletePdfListItemBoundary, deletePdfTextRecordBoundary, enterPdfListItem, pdfListItemLevelRange, setPdfListItemLevel, splitPdfTextRecord } from '../../features/pdf/pdf-structured-records.ts'
import { navigatePdfTableCell, type PdfTableCellPosition } from '../../features/pdf/pdf-table-structure.ts'
import { changePdfInlineRecord, pdfInlineAppearance, pdfInlineRecordAtPoint, pdfInlineRecords } from './pdf-inline-record.ts'
import type { PdfPagePoint } from './pdf-text-selection.ts'
import { hitPdfInlineCanvas, pdfInlineCanvasGeometry, pdfInlineLocalPoint } from './pdf-inline-canvas.ts'
import { pdfInlinePlacement } from './pdf-inline-record.ts'

interface Draft {
  object: PdfContentObject; value: string; composing: boolean; body?: PdfStructuredContent; initialBody?: PdfStructuredContent
  recordId?: string; records: readonly PdfContentRecordLayout[]; layoutBody?: PdfStructuredContent; focusVersion: number; caret?: number
}

export function usePdfInlineText(host: {
  pdf: () => FPdf; studio: () => OfficeStudio; pageId: () => string; revision: () => number
  allowed: () => boolean; selectedId?: () => string | undefined
  focus: () => void; report: (reason: unknown) => void
}) {
  const draft = shallowRef<Draft>()
  const busy = shallowRef(false)
  let origin: { pdf: FPdf; studio: OfficeStudio; pageId: string; revision: number; userId: string; objectId: string } | undefined
  let task: AbortController | undefined
  let reflowTask: AbortController | undefined
  let reflowTimer: ReturnType<typeof setTimeout> | undefined
  function owned(): boolean {
    return !!origin && !origin.studio.isDisposed && origin.pdf === host.pdf() && origin.studio === host.studio()
      && origin.pageId === host.pageId() && origin.userId === origin.studio.currentUserId
      && (!host.selectedId || host.selectedId() === origin.objectId)
      && host.allowed() && origin.pdf.can('edit') && origin.pdf.getRevision() === origin.revision
  }
  const locked = computed(() => !!host.studio().getCommandDisabledReasons(PDF_COMMANDS.updateContentObject, host.pdf().getId()).length)
  function current(): boolean { return owned() && !locked.value }
  function abortReflow(): void {
    if (reflowTimer !== undefined) clearTimeout(reflowTimer)
    reflowTimer = undefined
    reflowTask?.abort(); reflowTask = undefined
  }
  function abort(): void { abortReflow(); task?.abort(); task = undefined; busy.value = false }
  function clear(): void { abort(); origin = undefined; draft.value = undefined }
  function cancel(): void { clear(); host.focus() }
  function commit(focus = false): boolean {
    const editing = draft.value, owner = origin
    if (!editing || !owner) { abort(); origin = undefined; return true }
    if (!owned()) { clear(); return true }
    if (editing.composing || busy.value || locked.value) return false
    try {
      const patch = editing.body ? editing.body !== editing.initialBody
        && JSON.stringify(normalizePdfStructuredContent(editing.body)) !== JSON.stringify(normalizePdfStructuredContent(editing.initialBody!)) ? { body: editing.body } : undefined
        : editing.value !== editing.object.text ? { text: editing.value } : undefined
      if (patch && !owner.pdf.updateContentObject(owner.pageId, editing.object.id, patch)) return false
      clear()
      if (focus) host.focus()
      return true
    } catch (reason) { host.report(reason); return false }
  }
  async function start(object: PdfContentObject, point?: PdfPagePoint, cell?: PdfTableCellPosition): Promise<boolean> {
    if ((!object.body && object.kind !== 'text') || !host.allowed() || !commit()) return false
    const studio = host.studio(), pdf = host.pdf()
    const owner = { pdf, studio, revision: pdf.getRevision(), pageId: host.pageId(), userId: studio.currentUserId, objectId: object.id }
    origin = owner
    if (!current()) { clear(); return false }
    if (!object.body) { draft.value = { object, value: object.text, composing: false, records: [], focusVersion: 0 }; return true }
    const controller = new AbortController()
    task = controller; busy.value = true
    try {
      let body = object.body
      if (body.kind === 'paragraph' && !body.blocks.length) body = { ...body, blocks: [{ id: nextPdfRecordId('paragraph', []), text: '' }] }
      else if (body.kind === 'list' && !body.items.length) body = { ...body, items: [{ id: nextPdfRecordId('item', []), text: '', level: 0 }] }
      const records = await pdf.getContentLayout(owner.pageId, object.id, { body, signal: controller.signal })
      if (task !== controller || origin !== owner || !current()) return false
      const page = pdf.getPageById(owner.pageId)!.getGeometry()
      const w = page.rotation % 180 === 0 ? page.width : page.height, h = page.rotation % 180 === 0 ? page.height : page.width
      const id = point ? pdfInlineRecordAtPoint(object, records, point, w, h, page.rotation)
        : body.kind === 'table' && cell ? body.cells[cell.row * body.columnCount + cell.column]?.id : records[0]?.id
      const record = pdfInlineRecords(body).find(record => record.id === id)
      if (!record || !records.some(layout => layout.id === record.id)) throw new RangeError('文字超出对象边界，请先扩大对象。')
      if (body.kind === 'table' && records.some(layout => layout.id === id && layout.textColor && !layout.textBounds)) {
        throw new RangeError('单元格内边距占满了输入区域，请先减小内边距或扩大表格。')
      }
      let caret: number | undefined
      const layout = records.find(layout => layout.id === record.id)
      if (point && layout) {
        const box = pdfInlinePlacement(object, layout.bounds, w, h, page.rotation)
        const local = pdfInlineLocalPoint(point.x * w, point.y * h, box.left + box.width / 2, box.top + box.height / 2, box.width, box.height, box.angle)
        const geometry = pdfInlineCanvasGeometry(layout, box.width, box.height, object.direction)
        if (geometry) caret = hitPdfInlineCanvas(geometry, local.x, local.y)?.offset
      }
      draft.value = { object, body, initialBody: body, layoutBody: body, recordId: record.id, value: record.text, records, composing: false, focusVersion: 0, caret }
      return true
    } catch (reason) { if (!controller.signal.aborted && origin === owner && current()) host.report(reason); return false }
    finally { if (task === controller) { task = undefined; busy.value = false; if (!draft.value) origin = undefined } }
  }
  function change(value: string): void {
    const editing = draft.value
    if (!editing || !owned() || busy.value) return
    try {
      draft.value = { ...editing, value, body: editing.body && editing.recordId ? changePdfInlineRecord(editing.body, editing.recordId, value) : undefined }
      scheduleReflow()
    } catch (reason) { host.report(reason) }
  }
  function composition(composing: boolean): void {
    if (!draft.value || draft.value.composing === composing) return
    if (composing) abort()
    draft.value = { ...draft.value, composing }
    if (!composing) scheduleReflow()
  }
  function scheduleReflow(): void {
    abortReflow()
    if (!draft.value?.body || draft.value.composing || busy.value || !current()) return
    // Coalesce typing; input remains available while the native layout is pending.
    reflowTimer = setTimeout(() => { reflowTimer = undefined; void reflow() }, 100)
  }
  async function reflow(): Promise<void> {
    const editing = draft.value, owner = origin, body = editing?.body
    if (!editing || !owner || !body || editing.composing || busy.value || !current()) return
    const controller = new AbortController()
    reflowTask = controller
    try {
      const records = await owner.pdf.getContentLayout(owner.pageId, editing.object.id, { body, signal: controller.signal })
      if (reflowTask !== controller || origin !== owner || !current() || draft.value?.body !== body || draft.value.composing) return
      if (records.some(record => record.id === editing.recordId)) draft.value = { ...draft.value, records, layoutBody: body }
    } catch (reason) { if (!controller.signal.aborted && origin === owner && current()) host.report(reason) }
    finally { if (reflowTask === controller) reflowTask = undefined }
  }
  async function transition(body: PdfStructuredContent, id: string, caret?: number): Promise<void> {
    const editing = draft.value, owner = origin
    if (!editing || !owner || !current() || editing.composing || busy.value) return
    abortReflow()
    const controller = new AbortController()
    task = controller; busy.value = true
    try {
      const records = await owner.pdf.getContentLayout(owner.pageId, editing.object.id, { body, signal: controller.signal })
      if (task !== controller || origin !== owner || !current() || draft.value !== editing) return
      const record = pdfInlineRecords(body).find(record => record.id === id)
      if (!record || !records.some(layout => layout.id === id)) throw new RangeError('文字超出对象边界，请先扩大对象。')
      if (body.kind === 'table' && records.some(layout => layout.id === id && layout.textColor && !layout.textBounds)) {
        throw new RangeError('单元格内边距占满了输入区域，请先减小内边距或扩大表格。')
      }
      draft.value = { ...editing, body, layoutBody: body, records, recordId: id, value: record.text, focusVersion: editing.focusVersion + 1, caret }
    } catch (reason) { if (!controller.signal.aborted && origin === owner && current()) host.report(reason) }
    finally { if (task === controller) { task = undefined; busy.value = false } }
  }
  function split(start: number, end: number): void {
    const editing = draft.value, body = editing?.body, id = editing?.recordId
    if (!editing || !body || !id || body.kind === 'table' || !current() || editing.composing || busy.value) return
    try {
      if (body.kind === 'paragraph') {
        const result = splitPdfTextRecord(body.blocks, id, start, end)
        void transition({ ...body, blocks: result.records }, result.id, 0)
      } else {
        const result = enterPdfListItem(body.items, id, start, end)
        void transition({ ...body, items: result.records }, result.id, 0)
      }
    } catch (reason) { host.report(reason) }
  }
  function deleteBoundary(direction: 'forward' | 'backward', start: number, end = start): void {
    const editing = draft.value, body = editing?.body, id = editing?.recordId
    if (!editing || !body || !id || body.kind === 'table' || !current() || editing.composing || busy.value) return
    try {
      if (body.kind === 'paragraph') {
        const result = deletePdfTextRecordBoundary(body.blocks, id, direction, start, end)
        if (result) void transition({ ...body, blocks: result.records }, result.id, result.offset)
      } else {
        const result = deletePdfListItemBoundary(body.items, id, direction, start, end)
        if (result) void transition({ ...body, items: result.records }, result.id, result.offset)
      }
    } catch (reason) { host.report(reason) }
  }
  function navigate(direction: 'forward' | 'backward', start = 0, end = start): void {
    const editing = draft.value, body = editing?.body, id = editing?.recordId
    if (!editing || !body || !id || !current() || editing.composing || busy.value) return
    try {
      const index = pdfInlineRecords(body).findIndex(record => record.id === id)
      if (body.kind === 'table') {
        const next = navigatePdfTableCell(body, { row: Math.floor(index / body.columnCount), column: index % body.columnCount }, direction)
        void transition(next.table, next.table.cells[next.cell.row * next.table.columnCount + next.cell.column]!.id)
      } else if (body.kind === 'list' && !body.items[index]?.paragraph && index > 0 && start === 0) {
        const level = body.items[index]!.level + (direction === 'forward' ? 1 : -1)
        const range = pdfListItemLevelRange(body.items, index)
        if (level >= range.min && level <= range.max) void transition({ ...body, items: setPdfListItemLevel(body.items, id, level) }, id, 0)
      } else if (direction === 'forward') {
        // Reuse Enter's UTF-16 range validation before replacing the selection.
        splitPdfTextRecord([{ id, text: editing.value }], id, start, end)
        const value = editing.value.slice(0, start) + '\t' + editing.value.slice(end)
        void transition(changePdfInlineRecord(body, id, value), id, start + 1)
      }
    } catch (reason) { host.report(reason) }
  }
  watch([host.pdf, host.studio, host.pageId, host.revision, () => host.studio().currentUserId, host.allowed,
    () => host.selectedId?.()], () => { if (origin && !owned()) clear() })
  watch(locked, blocked => {
    if (blocked) abort()
    else if (draft.value) scheduleReflow()
  })
  onScopeDispose(clear)
  const recordLayout = computed(() => draft.value?.records.find(record => record.id === draft.value?.recordId))
  const layoutCurrent = computed(() => !!draft.value?.body && draft.value.body === draft.value.layoutBody)
  const appearance = computed(() => draft.value && pdfInlineAppearance(draft.value.object, draft.value.body, draft.value.recordId, recordLayout.value))
  const bounds = computed(() => recordLayout.value?.bounds)
  const textBounds = computed(() => recordLayout.value?.textBounds)
  return { draft, busy, locked, appearance, bounds, textBounds, layout: recordLayout, layoutCurrent, start, commit, cancel, change, composition, split, navigate, deleteBoundary }
}
