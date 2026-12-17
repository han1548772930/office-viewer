import { PdfObjectKind } from '../../features/pdf/pdf-kinds.ts'
import { computed, onScopeDispose, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { PDF_COMMANDS, type FPdf, type PdfContentObject } from '../../api/pdf-facade.ts'
import type { PdfBlockTextStyle, PdfParagraphStyle, PdfStructuredContent, PdfTableCellStyle, PdfTableTheme, PdfTextListStyle } from '../../features/pdf/pdf-structured-content.ts'
import { formatPdfTextList, pdfTextRecordListStyle } from '../../features/pdf/pdf-text-formatting.ts'
import { formatPdfTableCell } from '../../features/pdf/pdf-table-formatting.ts'
import { nextPdfRecordId, normalizePdfStructuredContent, normalizePdfTextRuns, pdfStructuredRgb } from '../../features/pdf/pdf-structured-content.ts'
import type { PdfContentRecordLayout } from '../../features/pdf/pdf-native-client.ts'
import { deletePdfListItemBoundary, deletePdfTextRecordBoundary, enterPdfListItem, enterPdfTextRecord, pdfListItemLevelRange, pdfTextRecordStyleAt,
  setPdfListItemLevel, setPdfTextRecordRangeStyle, validatePdfTextRecordSelection } from '../../features/pdf/pdf-structured-records.ts'
import { navigatePdfTableCell, pdfTableRangeAtCell, type PdfTableCellPosition } from '../../features/pdf/pdf-table-structure.ts'
import { isPlainPdfTextBoxContent, pdfTextBoxContent, pdfTextBoxText } from '../../features/pdf/pdf-text-box-content.ts'
import { changePdfInlineRecord, pdfInlineAppearance, pdfInlineRecordAtPoint, pdfInlineRecords } from './pdf-inline-record.ts'
import type { PdfPagePoint } from './pdf-text-selection.ts'
import { hitPdfInlineCanvas, pdfInlineCanvasGeometry, pdfInlineLocalPoint } from './pdf-inline-canvas.ts'
import { pdfInlinePlacement } from './pdf-inline-record.ts'

interface Draft {
  object: PdfContentObject; value: string; composing: boolean; body?: PdfStructuredContent; initialBody?: PdfStructuredContent
  initialBounds: PdfContentObject['bounds']; autoFitOverflow?: boolean
  recordId?: string; records: readonly PdfContentRecordLayout[]; layoutBody?: PdfStructuredContent; focusVersion: number; caret?: number
  selection: { start: number; end: number }
}

export function usePdfInlineText(host: {
  pdf: () => FPdf; studio: () => OfficeStudio; pageId: () => string; revision: () => number
  allowed: () => boolean; selectedId?: () => string | undefined
  zoom?: () => number
  focus: () => void; report: (reason: unknown) => void
}) {
  const draft = shallowRef<Draft>()
  const busy = shallowRef(false)
  const emptySelection = Object.freeze({ start: 0, end: 0 })
  const selection = computed(() => draft.value?.selection ?? emptySelection)
  const pendingStyle = shallowRef<{ recordId: string; offset: number; style: PdfBlockTextStyle }>()
  const insertionStyle = computed(() => pendingStyle.value?.recordId === draft.value?.recordId ? pendingStyle.value?.style : undefined)
  let origin: { pdf: FPdf; studio: OfficeStudio; pageId: string; revision: number; userId: string; objectId: string } | undefined
  let publishing = false
  let task: AbortController | undefined
  let reflowTask: AbortController | undefined
  let reflowTimer: ReturnType<typeof setTimeout> | undefined
  let pendingCommit: { owner: NonNullable<typeof origin>; body: PdfStructuredContent; focus: boolean } | undefined
  function ownsView(owner: NonNullable<typeof origin>): boolean {
    return !owner.studio.isDisposed && owner.pdf === host.pdf() && owner.studio === host.studio()
      && owner.pageId === host.pageId() && owner.userId === owner.studio.currentUserId
      && (!host.selectedId || host.selectedId() === owner.objectId)
  }
  function owned(): boolean {
    const owner = origin
    // Permission providers can synchronously change the active user or target.
    // Keep their return value tied to the session that requested authorization.
    return !!owner && ownsView(owner) && host.allowed() && origin === owner && ownsView(owner)
      && owner.pdf.can('edit') && origin === owner && ownsView(owner)
      && owner.pdf.getRevision() === owner.revision && origin === owner && ownsView(owner)
      && host.allowed() && origin === owner && ownsView(owner)
  }
  const locked = computed(() => !!host.studio().getCommandDisabledReasons(PDF_COMMANDS.updateContentObject, host.pdf().getId()).length)
  function current(): boolean {
    const owner = origin
    return !!owner && owned() && !locked.value && origin === owner && ownsView(owner) && host.allowed()
      && origin === owner && ownsView(owner) && owner.pdf.getRevision() === owner.revision
      && origin === owner && ownsView(owner)
  }
  function abortReflow(): void {
    if (reflowTimer !== undefined) clearTimeout(reflowTimer)
    reflowTimer = undefined
    reflowTask?.abort(); reflowTask = undefined
  }
  function abort(): void { abortReflow(); task?.abort(); task = undefined; busy.value = false }
  function clear(): void { abort(); origin = undefined; draft.value = undefined; pendingStyle.value = undefined; pendingCommit = undefined }
  function cancel(): void {
    const owner = origin
    clear()
    if (owner && ownsView(owner) && host.allowed() && ownsView(owner)) host.focus()
  }
  function commit(focus = false): boolean {
    const editing = draft.value, owner = origin
    // Publication can synchronously notify command listeners which try to
    // commit again (or dispose this editor). Never publish a second patch.
    if (publishing || busy.value) return false
    if (!editing || !owner) return true
    if (!owned()) { if (origin === owner) clear(); return !origin }
    if (editing.composing || locked.value) return false
    // A command-lock resolver is also an extension callback. Revalidate after
    // it runs, before using the captured body or publishing a content patch.
    if (!owned()) { if (origin === owner) clear(); return !origin }
    if (origin !== owner || draft.value !== editing) return false
    publishing = true
    try {
      let patch: Partial<Pick<PdfContentObject, 'body' | 'text' | 'bounds'>> | undefined
      if (editing.body) {
        if (editing.body !== editing.initialBody
          && JSON.stringify(normalizePdfStructuredContent(editing.body)) !== JSON.stringify(normalizePdfStructuredContent(editing.initialBody!))) {
          patch = editing.object.kind === PdfObjectKind.TEXT && !editing.object.body && editing.body.kind === PdfObjectKind.PARAGRAPH
            && isPlainPdfTextBoxContent(editing.body) ? { text: pdfTextBoxText(editing.body) } : { body: editing.body }
        }
      } else if (editing.value !== editing.object.text) patch = { text: editing.value }
      const resized = editing.initialBounds.some((value, index) => Math.abs(value - editing.object.bounds[index]!) > 1e-10)
      if (resized) patch = { ...patch, bounds: editing.object.bounds }
      if (patch && editing.body && autoFits(editing.object, editing.body) && editing.layoutBody !== editing.body) {
        pendingCommit = { owner, body: editing.body, focus }
        if (reflowTimer !== undefined) clearTimeout(reflowTimer)
        reflowTimer = undefined
        if (!reflowTask) void reflow()
        return false
      }
      if (patch && !owner.pdf.updateContentObject(owner.pageId, editing.object.id, patch)) return false
      // A successful update advances revision; compare session identity and
      // view ownership, not the pre-commit model revision.
      if (origin !== owner || draft.value !== editing) return false
      clear()
      if (!ownsView(owner) || !host.allowed() || !ownsView(owner)) return false
      if (focus) host.focus()
      return true
    } catch (reason) { host.report(reason); return false }
    finally { publishing = false }
  }
  async function start(object: PdfContentObject, point?: PdfPagePoint, cell?: PdfTableCellPosition): Promise<boolean> {
    if ((!object.body && object.kind !== PdfObjectKind.TEXT) || !host.allowed() || !commit()) return false
    const studio = host.studio(), pdf = host.pdf()
    const owner = { pdf, studio, revision: pdf.getRevision(), pageId: host.pageId(), userId: studio.currentUserId, objectId: object.id }
    origin = owner
    if (!current()) { clear(); return false }
    if (!object.body && object.wordArt) { draft.value = { object, initialBounds: object.bounds, value: object.text, composing: false, records: [], focusVersion: 0, selection: emptySelection }; return true }
    const controller = new AbortController()
    task = controller; busy.value = true
    try {
      // Simple text boxes use the same native glyph/caret layout as paragraph
      // stories. The temporary body becomes durable only after a real change.
      let body = object.kind === PdfObjectKind.TEXT && !object.wordArt ? pdfTextBoxContent(object.text, object.body) : object.body!
      if (body.kind === PdfObjectKind.PARAGRAPH && !body.blocks.length) body = { ...body, blocks: [{ id: nextPdfRecordId('paragraph', []), text: '' }] }
      else if (body.kind === PdfObjectKind.LIST && !body.items.length) body = { ...body, items: [{ id: nextPdfRecordId('item', []), text: '', level: 0 }] }
      const records = await pdf.getContentLayout(owner.pageId, object.id, { body, signal: controller.signal })
      if (task !== controller || origin !== owner || !current()) return false
      const page = pdf.getPageById(owner.pageId)!.getGeometry()
      const w = page.rotation % 180 === 0 ? page.width : page.height, h = page.rotation % 180 === 0 ? page.height : page.width
      const anchor = !point && body.kind === PdfObjectKind.TABLE && cell ? pdfTableRangeAtCell(body, cell) : undefined
      const id = point ? pdfInlineRecordAtPoint(object, records, point, w, h, page.rotation)
        : body.kind === PdfObjectKind.TABLE && anchor ? body.cells[anchor.top * body.columnCount + anchor.left]?.id : records[0]?.id
      const record = pdfInlineRecords(body).find(record => record.id === id)
      if (!record || !records.some(layout => layout.id === record.id)) throw new RangeError('文字超出对象边界，请先扩大对象。')
      if (body.kind === PdfObjectKind.TABLE && records.some(layout => layout.id === id && layout.textColor && !layout.textBounds)) {
        throw new RangeError('单元格内边距占满了输入区域，请先减小内边距或扩大表格。')
      }
      let caret: number | undefined
      const layout = records.find(layout => layout.id === record.id)
      if (point && layout) {
        const box = pdfInlinePlacement(object, layout.editorBounds ?? layout.bounds, w, h, page.rotation)
        const local = pdfInlineLocalPoint(point.x * w, point.y * h, box.left + box.width / 2, box.top + box.height / 2, box.width, box.height, box.angle, object.flipX, object.flipY)
        const geometry = pdfInlineCanvasGeometry(layout, box.width, box.height, object.direction)
        if (geometry) caret = hitPdfInlineCanvas(geometry, local.x, local.y)?.offset
      }
      draft.value = { object, initialBounds: object.bounds, body, initialBody: body, layoutBody: body, recordId: record.id, value: record.text, records, composing: false, focusVersion: 0, caret,
        selection: { start: caret ?? 0, end: caret ?? 0 } }
      pendingStyle.value = undefined
      return true
    } catch (reason) { if (!controller.signal.aborted && origin === owner && current()) host.report(reason); return false }
    finally { if (task === controller) { task = undefined; busy.value = false; if (!draft.value) origin = undefined } }
  }
  function change(value: string, inputType?: string): void {
    const editing = draft.value
    if (!editing || !owned() || busy.value) return
    if (value === editing.value) return
    try {
      const pending = pendingStyle.value, added = value.length - editing.value.length
      let insertion = pending && pending.recordId === editing.recordId ? { start: pending.offset, end: pending.offset } : editing.selection
      if (insertion.start === insertion.end && added < 0) {
        const backward = ['deleteContentBackward', 'deleteWordBackward', 'deleteSoftLineBackward', 'deleteHardLineBackward'].includes(inputType ?? '')
        const forward = ['deleteContentForward', 'deleteWordForward', 'deleteSoftLineForward', 'deleteHardLineForward'].includes(inputType ?? '')
        const removed = backward ? { start: insertion.start + added, end: insertion.end }
          : forward ? { start: insertion.start, end: insertion.end - added } : undefined
        if (removed && removed.start >= 0 && removed.end <= editing.value.length) {
          validatePdfTextRecordSelection(editing.value, removed.start, removed.end)
          insertion = removed
        }
      }
      const insertedLength = added + insertion.end - insertion.start
      const exact = insertedLength >= 0 && value.slice(0, insertion.start) === editing.value.slice(0, insertion.start)
        && value.slice(insertion.start + insertedLength) === editing.value.slice(insertion.end)
      const clamp = (offset: number) => {
        let next = Math.min(offset, value.length)
        if (next > 0 && /[\uD800-\uDBFF]/u.test(value[next - 1]!) && /[\uDC00-\uDFFF]/u.test(value[next] ?? '')) next--
        return next
      }
      const nextSelection = exact ? { start: clamp(insertion.start + insertedLength), end: clamp(insertion.start + insertedLength) }
        : { start: clamp(editing.selection.start), end: clamp(editing.selection.end) }
      let body = editing.body && editing.recordId ? changePdfInlineRecord(editing.body, editing.recordId, value, insertion) : undefined
      if (pending && body && pending.recordId === editing.recordId && value !== editing.value) {
        const offset = pending.offset
        // A collapsed caret style applies only to the exact insertion at its retained boundary.
        // Do not infer formatting from a repeated-text prefix/suffix diff elsewhere in the record.
        if (added > 0 && value.slice(0, offset) === editing.value.slice(0, offset)
          && value.slice(offset + added) === editing.value.slice(offset)) {
          body = formatRange(body, pending.recordId, offset, offset + added, pending.style)
          pendingStyle.value = { ...pending, offset: offset + added }
        } else pendingStyle.value = undefined
      }
      // Body and UTF-16 selection are one publication so synchronous toolbar readers
      // never observe the old range against shortened or replaced text.
      draft.value = { ...editing, value, body, selection: nextSelection }
      pendingCommit = undefined
      scheduleReflow()
    } catch (reason) { host.report(reason) }
  }
  function select(start: number, end: number): void {
    const editing = draft.value
    if (!editing || !owned() || editing.composing || busy.value) return
    try {
      validatePdfTextRecordSelection(editing.value, start, end)
      if (selection.value.start === start && selection.value.end === end) return
      draft.value = { ...editing, selection: { start, end } }
      if (pendingStyle.value && (start !== end || start !== pendingStyle.value.offset)) pendingStyle.value = undefined
    } catch (reason) { host.report(reason) }
  }
  function formatRange(body: PdfStructuredContent, id: string, start: number, end: number, style: PdfBlockTextStyle): PdfStructuredContent {
    if (body.kind === PdfObjectKind.PARAGRAPH) return { ...body, blocks: body.blocks.map(record => record.id === id ? setPdfTextRecordRangeStyle(record, start, end, style) : record) }
    if (body.kind === PdfObjectKind.LIST) return { ...body, items: body.items.map(record => record.id === id ? setPdfTextRecordRangeStyle(record, start, end, style) : record) }
    const { fill, ...textStyle } = style
    return { ...body, cells: body.cells.map(cell => cell.id === id ? { ...cell, style: { ...cell.style, ...textStyle,
      ...(Object.hasOwn(style, 'fill') ? { fontColor: fill } : {}) } } : cell) }
  }
  function formatText(style: PdfBlockTextStyle): boolean {
    const editing = draft.value, body = editing?.body, id = editing?.recordId
    if (!editing || !body || !id || !current() || editing.composing || busy.value) return false
    try {
      const { start, end } = selection.value
      validatePdfTextRecordSelection(editing.value, start, end)
      if (body.kind !== PdfObjectKind.TABLE && start === end && editing.value) {
        const record = (body.kind === PdfObjectKind.PARAGRAPH ? body.blocks : body.items).find(record => record.id === id)!
        const inherited = pendingStyle.value?.recordId === id && pendingStyle.value.offset === start
          ? pendingStyle.value.style : pdfTextRecordStyleAt(record, start, 'backward')
        const normalized = normalizePdfTextRuns('x', [{ start: 0, end: 1, textStyle: { ...inherited, ...style } }])![0]!.textStyle!
        pendingStyle.value = { recordId: id, offset: start, style: normalized }
        return true
      }
      const next = normalizePdfStructuredContent(formatRange(body, id, start, end, style))
      draft.value = { ...editing, body: next }
      pendingStyle.value = undefined
      scheduleReflow(style.fontSize !== undefined)
      return true
    } catch (reason) { host.report(reason); return false }
  }
  function formatParagraph(style: PdfParagraphStyle): boolean {
    const editing = draft.value, body = editing?.body, id = editing?.recordId
    if (!editing || !body || !id || !current() || editing.composing || busy.value) return false
    try {
      let next: PdfStructuredContent
      if (body.kind === PdfObjectKind.PARAGRAPH) next = { ...body, blocks: body.blocks.map(record => record.id === id ? { ...record, style: { ...record.style, ...style } } : record) }
      else if (body.kind === PdfObjectKind.LIST) next = { ...body, items: body.items.map(record => record.id === id ? { ...record, style: { ...record.style, ...style } } : record) }
      else {
        if (Object.entries(style).some(([key, value]) => key !== 'align' && value !== undefined)) return false
        if (!Object.hasOwn(style, 'align')) return true
        next = { ...body, cells: body.cells.map(cell => cell.id === id ? { ...cell, style: { ...cell.style, horizontalAlignment: style.align } } : cell) }
      }
      draft.value = { ...editing, body: normalizePdfStructuredContent(next) }
      scheduleReflow()
      return true
    } catch (reason) { host.report(reason); return false }
  }
  function formatList(style: PdfTextListStyle | null): boolean {
    const editing = draft.value, body = editing?.body, id = editing?.recordId
    if (!editing || !body || !id || !current() || editing.composing || busy.value) return false
    try {
      const next = normalizePdfStructuredContent(formatPdfTextList(body, style, id))
      draft.value = { ...editing, body: next }
      scheduleReflow()
      return true
    } catch (reason) { host.report(reason); return false }
  }
  function clearCellFormatting(): boolean {
    const editing = draft.value, body = editing?.body, id = editing?.recordId
    if (!editing || body?.kind !== PdfObjectKind.TABLE || !id || !current() || editing.composing || busy.value) return false
    const cell = body.cells.find(cell => cell.id === id)
    if (!cell) return false
    if (cell.style === undefined) return true
    try {
      const next = normalizePdfStructuredContent({ ...body, cells: body.cells.map(cell => cell.id === id ? { ...cell, style: undefined } : cell) })
      draft.value = { ...editing, body: next }
      scheduleReflow()
      return true
    } catch (reason) { host.report(reason); return false }
  }
  function formatTable(style?: PdfTableCellStyle, theme?: PdfTableTheme): boolean {
    const editing = draft.value, body = editing?.body, id = editing?.recordId
    if (!editing || body?.kind !== PdfObjectKind.TABLE || !id || !current() || editing.composing || busy.value) return false
    try {
      const next = style ? formatPdfTableCell(body, id, style) : normalizePdfStructuredContent({ ...body, theme })
      draft.value = { ...editing, body: next }
      scheduleReflow()
      return true
    } catch (reason) { host.report(reason); return false }
  }
  function composition(composing: boolean): void {
    if (!draft.value || draft.value.composing === composing) return
    if (composing) abort()
    draft.value = { ...draft.value, composing }
    if (!composing) scheduleReflow()
  }
  function scheduleReflow(immediate = false): void {
    if (reflowTimer !== undefined) clearTimeout(reflowTimer)
    reflowTimer = undefined
    if (!draft.value?.body || draft.value.body === draft.value.layoutBody || draft.value.composing || busy.value || !current()) return
    // Keep one native layout in flight. Restarting its Worker on each keystroke
    // repeatedly discards initialization and parsing; the latest body is queued
    // instead, and an older result can never replace the current input draft.
    if (immediate) void reflow()
    else reflowTimer = setTimeout(() => { reflowTimer = undefined; void reflow() }, 100)
  }
  function autoFits(object: PdfContentObject, body: PdfStructuredContent): boolean {
    return object.autoFit === 'resizeShape' && body.kind === PdfObjectKind.PARAGRAPH
      && !object.wordArt && (object.kind === PdfObjectKind.PARAGRAPH || object.kind === PdfObjectKind.TEXT)
  }
  async function layoutPreview(owner: NonNullable<typeof origin>, object: PdfContentObject, body: PdfStructuredContent, signal: AbortSignal) {
    if (autoFits(object, body)) {
      const fit = await owner.pdf.getContentAutoFitLayout(owner.pageId, object.id, { body, zoom: host.zoom?.() ?? 1, signal })
      return { object: { ...object, bounds: fit.bounds }, records: fit.records, overflow: fit.overflow }
    }
    const records = await owner.pdf.getContentLayout(owner.pageId, object.id, { body, signal })
    return { object, records, overflow: false }
  }
  async function reflow(): Promise<void> {
    const editing = draft.value, owner = origin, body = editing?.body
    if (!editing || !owner || !body || reflowTask || editing.composing || busy.value || !current()) return
    const controller = new AbortController()
    reflowTask = controller
    try {
      const { object, records, overflow } = await layoutPreview(owner, editing.object, body, controller.signal)
      if (reflowTask !== controller || origin !== owner || !current() || draft.value?.body !== body || draft.value.composing) return
      if (overflow || records.some(record => record.id === editing.recordId)) {
        draft.value = { ...draft.value, object, records, layoutBody: body, autoFitOverflow: overflow }
        const requested = pendingCommit
        if (requested?.owner === owner && requested.body === body) {
          pendingCommit = undefined
          commit(requested.focus)
        }
      }
    } catch (reason) {
      if (!controller.signal.aborted && origin === owner && current() && draft.value?.body === body
        && !draft.value.composing) host.report(reason)
    } finally {
      if (reflowTask === controller) {
        reflowTask = undefined
        const latest = draft.value
        // A trailing timer owns the debounce while typing. If it already fired
        // during this request (or commit flushed it), dispatch the newest body.
        if (origin === owner && latest?.body && latest.body !== body && latest.body !== latest.layoutBody
          && reflowTimer === undefined && !latest.composing && !busy.value && current()) void reflow()
      }
    }
  }
  async function transition(body: PdfStructuredContent, id: string, caret?: number, carryStyle?: PdfBlockTextStyle): Promise<void> {
    const editing = draft.value, owner = origin
    if (!editing || !owner || !current() || editing.composing || busy.value) return
    abortReflow()
    const controller = new AbortController()
    task = controller; busy.value = true
    try {
      const { object, records, overflow } = await layoutPreview(owner, editing.object, body, controller.signal)
      if (task !== controller || origin !== owner || !current() || draft.value !== editing) return
      const record = pdfInlineRecords(body).find(record => record.id === id)
      if (!record || !overflow && !records.some(layout => layout.id === id)) throw new RangeError('文字超出对象边界，请先扩大对象。')
      if (body.kind === PdfObjectKind.TABLE && records.some(layout => layout.id === id && layout.textColor && !layout.textBounds)) {
        throw new RangeError('单元格内边距占满了输入区域，请先减小内边距或扩大表格。')
      }
      draft.value = { ...editing, object, body, layoutBody: body, records, autoFitOverflow: overflow, recordId: id, value: record.text, focusVersion: editing.focusVersion + 1, caret,
        selection: { start: caret ?? 0, end: caret ?? 0 } }
      pendingStyle.value = carryStyle ? { recordId: id, offset: caret ?? 0, style: carryStyle } : undefined
    } catch (reason) { if (!controller.signal.aborted && origin === owner && current()) host.report(reason) }
    finally { if (task === controller) { task = undefined; busy.value = false } }
  }
  function split(start: number, end: number): boolean {
    const editing = draft.value, body = editing?.body, id = editing?.recordId
    if (!editing || !body || !id || body.kind === PdfObjectKind.TABLE || !current() || editing.composing || busy.value) return false
    try {
      const pending = pendingStyle.value?.recordId === id && pendingStyle.value.offset === start && start === end ? pendingStyle.value.style : undefined
      if (body.kind === PdfObjectKind.PARAGRAPH) {
        const result = enterPdfTextRecord(body.blocks, id, start, end)
        let next: PdfStructuredContent = { ...body, blocks: result.records }
        if (pending && !result.records.find(record => record.id === result.id)?.text) next = formatRange(next, result.id, 0, 0, pending)
        void transition(next, result.id, 0, pending)
      } else {
        const result = enterPdfListItem(body.items, id, start, end)
        let next: PdfStructuredContent = { ...body, items: result.records }
        if (pending && !result.records.find(record => record.id === result.id)?.text) next = formatRange(next, result.id, 0, 0, pending)
        void transition(next, result.id, 0, pending)
      }
      return true
    } catch (reason) { host.report(reason); return false }
  }
  function deleteBoundary(direction: 'forward' | 'backward', start: number, end = start): boolean {
    const editing = draft.value, body = editing?.body, id = editing?.recordId
    if (!editing || !body || !id || body.kind === PdfObjectKind.TABLE || !current() || editing.composing || busy.value) return false
    try {
      if (body.kind === PdfObjectKind.PARAGRAPH) {
        const result = deletePdfTextRecordBoundary(body.blocks, id, direction, start, end)
        if (!result) return false
        void transition({ ...body, blocks: result.records }, result.id, result.offset)
      } else {
        const result = deletePdfListItemBoundary(body.items, id, direction, start, end)
        if (!result) return false
        void transition({ ...body, items: result.records }, result.id, result.offset)
      }
      return true
    } catch (reason) { host.report(reason); return false }
  }
  function navigate(direction: 'forward' | 'backward', start = 0, end = start): boolean {
    const editing = draft.value, body = editing?.body, id = editing?.recordId
    if (!editing || !body || !id || !current() || editing.composing || busy.value) return false
    try {
      validatePdfTextRecordSelection(editing.value, start, end)
      const index = pdfInlineRecords(body).findIndex(record => record.id === id)
      if (index < 0) return false
      if (body.kind === PdfObjectKind.TABLE) {
        const next = navigatePdfTableCell(body, { row: Math.floor(index / body.columnCount), column: index % body.columnCount }, direction)
        void transition(next.table, next.table.cells[next.cell.row * next.table.columnCount + next.cell.column]!.id)
      } else if (body.kind === PdfObjectKind.PARAGRAPH && start === 0 && pdfTextRecordListStyle(body, id)) {
        const list = pdfTextRecordListStyle(body, id)!
        const level = (list.level ?? 0) + (direction === 'forward' ? 1 : -1)
        if (level < 0 || level > 8) return false
        void transition(formatPdfTextList(body, { ...list, level }, id), id, 0)
      } else if (body.kind === PdfObjectKind.LIST && pdfTextRecordListStyle(body, id) && index > 0 && start === 0) {
        const level = body.items[index]!.level + (direction === 'forward' ? 1 : -1)
        const range = pdfListItemLevelRange(body.items, index)
        if (level < range.min || level > range.max) return false
        void transition({ ...body, items: setPdfListItemLevel(body.items, id, level) }, id, 0)
      } else if (direction === 'forward') {
        const value = editing.value.slice(0, start) + '\t' + editing.value.slice(end)
        let next = changePdfInlineRecord(body, id, value, { start, end })
        const pending = pendingStyle.value?.recordId === id && pendingStyle.value.offset === start && start === end ? pendingStyle.value.style : undefined
        if (pending) next = formatRange(next, id, start, start + 1, pending)
        void transition(next, id, start + 1, pending)
      } else return false
      return true
    } catch (reason) { host.report(reason); return false }
  }
  watch([host.pdf, host.studio, host.pageId, host.revision, () => host.studio().currentUserId, host.allowed,
    () => host.selectedId?.()], () => { if (origin && !owned()) clear() })
  watch(locked, blocked => {
    if (blocked) abort()
    else if (draft.value) scheduleReflow()
  })
  onScopeDispose(clear)
  const dirty = computed(() => {
    const editing = draft.value
    return !!editing && (editing.composing || (editing.body ? editing.body !== editing.initialBody : editing.value !== editing.object.text)
      || editing.initialBounds.some((value, index) => Math.abs(value - editing.object.bounds[index]!) > 1e-10))
  })
  const recordLayout = computed(() => draft.value?.records.find(record => record.id === draft.value?.recordId))
  const layoutCurrent = computed(() => !!draft.value?.body && draft.value.body === draft.value.layoutBody)
  const appearance = computed(() => {
    const editing = draft.value
    if (!editing) return undefined
    const base = pdfInlineAppearance(editing.object, editing.body, editing.recordId,
      layoutCurrent.value ? recordLayout.value : undefined, editing.selection), pending = insertionStyle.value
    if (!pending) return base
    // The pending run is complete. A cleared attribute inherits the object,
    // not the preceding run that supplied the initial caret appearance.
    const defaults = editing.object
    return { ...base, fontName: pending.fontFamily ?? defaults.fontName, fontSize: pending.fontSize ?? defaults.fontSize,
      horizontalScale: pending.horizontalScale ?? defaults.horizontalScale, charSpacing: pending.charSpacing ?? defaults.charSpacing,
      bold: pending.bold ?? defaults.bold, italic: pending.italic ?? defaults.italic,
      underline: pending.underline ?? defaults.underline, strikeout: pending.strikeout ?? defaults.strikeout,
      baseline: pending.baseline ?? defaults.baseline,
      textBackgroundColor: pending.textBackgroundColor === undefined ? defaults.textBackgroundColor
        : pending.textBackgroundColor === null ? null : pdfStructuredRgb(pending.textBackgroundColor),
      textColor: pending.fill ? pdfStructuredRgb(pending.fill) : defaults.textColor }
  })
  const bounds = computed(() => recordLayout.value?.editorBounds ?? recordLayout.value?.bounds)
  const textBounds = computed(() => recordLayout.value?.textBounds)
  return { draft, busy, dirty, locked, appearance, bounds, textBounds, layout: recordLayout, layoutCurrent, selection, insertionStyle,
    start, commit, cancel, change, select, formatText, formatParagraph, formatList, formatTable, clearCellFormatting, composition, split, navigate, deleteBoundary }
}
