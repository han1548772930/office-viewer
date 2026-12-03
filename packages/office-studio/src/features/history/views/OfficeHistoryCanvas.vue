<script setup lang="ts">
import { Alert, Button, Form, FormItem, Select, Space, Tag, theme } from 'antdv-next'
import { computed, nextTick, ref, shallowRef, toRaw, watch } from 'vue'
import type { CellRange, DocumentModel, WorkbookModel } from '../../../domain/model'
import type { DrawCommand } from '../../../rendering/contracts'
import { cellAddress, parseAddress, type GridHit, type GridRange } from '../../../rendering/spreadsheet/layout'
import { toExcelWorkbookView } from '../../../services/excelViewAdapter'
import SpreadsheetCanvas from '../../../components/spreadsheet/SpreadsheetCanvas.vue'
import DocumentCanvasViewport from '../../../components/document/DocumentCanvasViewport.vue'
import ChartOverlay from '../../../components/ChartOverlay.vue'
import { formulaPresentationRenderSheet, effectiveFormulaHyperlink } from '../../formula/formula-presentation'
import { createSheetDrawingScene, sheetDrawingRefAffectedRanges } from '../../sheet-drawings/sheet-drawing-host'
import { captureSheetClipboard, sheetClipboardContent } from '../../sheet-workbench/sheet-clipboard'
import { parseSheetHyperlinkTarget } from '../../sheet-workbench/sheet-hyperlink'
import { worksheetHiddenState } from '../../sheet-workbench/sheet-worksheet-lifecycle'
import { drawingPaintOrder } from '../../drawing-groups'
import type { SheetDrawingRef } from '../../../domain/sheet-drawings'
import { documentStoredBlockHosts, documentBlockHostId, type DocumentAuxiliaryBlockHost } from '../../document/model/document-block-host'
import { DOCUMENT_STORY_KEYS, type DocumentStoryKey } from '../../document/model/document-story'
import { collapsedSelection, sameTarget, textTargets, type DocumentPoint, type DocumentSelection } from '../../document/model/document-model'
import { documentModelForBlockHost } from '../../document/services/document-block-host'
import { documentClipboardPermissions, documentSelectionClipboardData } from '../../document/services/document-clipboard'
import { documentNoteReferenceLocation } from '../../document/notes/document-note-references'
import type { DocumentNoteCanvasNavigationRequest } from '../../document/controllers/document-note-canvas'
import type { DocumentImageCanvasTarget } from '../../document/controllers/document-image-canvas'
import { documentHyperlinkTargetLocation, resolveDocumentHyperlinkOperation } from '../../../api/document-public-body'
import { historyDefaultWorksheetId, historyDocumentSelectionReadable, historyDrawingReadable, historySheetRangeReadable, historySlicerPageStart, historyWorksheetReadable } from '../office-history-access'
import type { OfficeHistoryLocation } from '../office-history-diff'
import { historyTextHighlights, type OfficeHistoryTextSegment } from '../office-history-text'
import { useHistorySlicerData } from '../use-history-slicer-data'
import type { OfficeStudio } from '../../../api/office-studio'
import OfficeOleSheetOverlay from '../../attachments/OfficeOleSheetOverlay.vue'
import { readOfficeOleResource } from '../../attachments/office-ole-resource'

const props = defineProps<{ model: WorkbookModel | DocumentModel; revision: number; userId: string; permissionAdminUserId?: string;
  zoom: number; location?: OfficeHistoryLocation; canCopy: boolean; locale?: string;
  textChanges?: OfficeHistoryTextSegment[]; textPrefixLength?: number; studio?: OfficeStudio }>()
const { token } = theme.useToken()
const sheetCanvas = ref<InstanceType<typeof SpreadsheetCanvas>>()
const documentCanvas = ref<InstanceType<typeof DocumentCanvasViewport>>()
const sheetId = ref(''), selectedKey = ref('A1'), anchorKey = ref('A1'), host = shallowRef<DocumentAuxiliaryBlockHost>()
const ranges = ref<GridRange[]>([{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }])
const selectedDrawings = shallowRef<readonly SheetDrawingRef[]>([])
const selectedDocumentImages = shallowRef<readonly string[]>([])
const selection = shallowRef<DocumentSelection>({ anchor: { blockId: '', offset: 0 }, focus: { blockId: '', offset: 0 } })
const chartCommands = shallowRef<DrawCommand[]>([]), error = ref('')
const inspectedSlicerId = ref('')
const workbook = computed(() => props.model.kind === 'workbook' ? props.model : undefined)
const document = computed(() => props.model.kind === 'document' ? props.model : undefined)
// A historical snapshot can share IDs with the current Unit. Attachment
// commands require the actual readonly owner of this exact displayed model.
const attachmentStudio = computed(() => {
  const studio = props.studio, model = props.model
  if (!studio?.isReadOnly || studio.isDisposed || !model.id) return
  const registered = model.kind === 'workbook' ? studio.getWorkbookModel(model.id) : studio.getDocumentModel(model.id)
  return registered && toRaw(registered) === toRaw(model) ? studio : undefined
})
const workbookView = computed(() => workbook.value ? toExcelWorkbookView(workbook.value) : undefined)
const renderSheets = computed(() => workbookView.value?.sheets.map(formulaPresentationRenderSheet) ?? [])
const sheet = computed(() => renderSheets.value.find(item => item.id === sheetId.value))
const sourceSheet = computed(() => workbook.value?.sheets.find(item => item.id === sheetId.value))
const slicerData = useHistorySlicerData({ workbook: () => workbook.value, sheet: () => sheet.value,
  revision: () => props.revision, userId: () => props.userId, locale: () => props.locale ?? 'zh-CN' })
const inspectedSlicer = computed(() => slicerData.controls.value.find(control => control.model.id === inspectedSlicerId.value))
function stepSlicer(direction: -1 | 1): void {
  const control = inspectedSlicer.value, start = historySlicerPageStart(control, direction)
  if (control && start !== undefined) slicerData.request(control.model.id, start)
}
const drawingScene = computed(() => workbook.value && sheet.value ? createSheetDrawingScene(workbook.value, sheet.value.id, { canEdit: () => false }) : undefined)
const drawingOrder = computed(() => drawingScene.value ? drawingPaintOrder(drawingScene.value) : undefined)
const readableSheets = computed(() => workbook.value?.sheets.filter(item => historyWorksheetReadable(item, props.userId)) ?? [])
function drawingVisible(ref: SheetDrawingRef): boolean {
  return !!workbook.value && !!sheet.value && !!drawingScene.value
    && historyDrawingReadable(workbook.value, sheet.value.id, drawingScene.value, ref, props.userId)
}
const permission = computed(() => ({ documentId: document.value?.id ?? '', userId: props.userId,
  permissionAdminUserId: props.permissionAdminUserId, readOnly: true }))
const scopedDocument = computed(() => document.value ? host.value ? documentModelForBlockHost(document.value, host.value) : document.value : undefined)
const hostOptions = computed(() => [{ value: '', label: '正文' }, ...(document.value ? documentStoredBlockHosts(document.value).filter(item => {
  const scoped = documentModelForBlockHost(document.value!, item.host)
  return textTargets(scoped).some(target => historyDocumentSelectionReadable(document.value!, collapsedSelection({ ...target, offset: 0 }), item.host, permission.value))
}).map(item => ({
  value: documentBlockHostId(item.host), label: item.host.kind === 'story' ? `${item.host.sectionId} · ${item.host.story}`
    : item.host.kind === 'note' ? `${item.host.noteKind === 'footnote' ? '脚注' : '尾注'} ${item.host.noteId}` : `${item.host.noteKind} · ${item.host.decoration}`,
})) : [])])
const hostValue = computed(() => host.value ? documentBlockHostId(host.value) : '')
const highlights = computed(() => {
  const selection = props.location?.kind === 'document' ? props.location.selection : undefined
  if (!selection || !sameTarget(selection.anchor, selection.focus)) return []
  const start = Math.min(selection.anchor.offset, selection.focus.offset), end = Math.max(selection.anchor.offset, selection.focus.offset)
  return props.textChanges && props.textPrefixLength !== undefined && start >= props.textPrefixLength
    ? historyTextHighlights(props.textChanges, start - props.textPrefixLength)
      .filter(span => span.start >= start && span.end <= end).map(span => ({ ...span, target: selection.anchor }))
    : [{ target: selection.anchor, start, end }]
})
function report(reason: unknown): void { error.value = reason instanceof Error ? reason.message : '历史画布操作失败。' }
function chooseHost(value: string): void {
  if (!hostOptions.value.some(option => option.value === value)) return
  host.value = value && document.value ? documentStoredBlockHosts(document.value).find(item => documentBlockHostId(item.host) === value)?.host : undefined
  const target = scopedDocument.value && textTargets(scopedDocument.value)[0]
  if (target) selectDocument(collapsedSelection({ ...target, offset: 0 }))
}
function selectRange(range: CellRange): void {
  selectedKey.value = cellAddress(range.startRow, range.startCol); anchorKey.value = selectedKey.value
  ranges.value = [{ startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol }]
}
function selectCell(key: string, pointer?: PointerEvent): void {
  const point = parseAddress(key)
  if (!point) return
  if (pointer?.shiftKey) { extendSelection(key); return }
  selectedKey.value = key; anchorKey.value = key
  ranges.value = [{ startRow: point.row, endRow: point.row, startColumn: point.column, endColumn: point.column }]
}
function extendSelection(key: string): void {
  const start = parseAddress(anchorKey.value), end = parseAddress(key)
  if (!start || !end) return
  selectedKey.value = key
  ranges.value = [{ startRow: Math.min(start.row, end.row), endRow: Math.max(start.row, end.row),
    startColumn: Math.min(start.column, end.column), endColumn: Math.max(start.column, end.column) }]
}
function selectHeader(hit: GridHit): void {
  if (!sheet.value) return
  if (hit.kind === 'row') selectRange({ startRow: hit.row, endRow: hit.row, startCol: 0, endCol: sheet.value.columnCount - 1 })
  else if (hit.kind === 'column') selectRange({ startRow: 0, endRow: sheet.value.rowCount - 1, startCol: hit.column, endCol: hit.column })
  else if (hit.kind === 'all') selectRange({ startRow: 0, endRow: sheet.value.rowCount - 1, startCol: 0, endCol: sheet.value.columnCount - 1 })
}
function copySheet(event: ClipboardEvent): void {
  event.preventDefault()
  if (!props.canCopy || !event.clipboardData || !workbook.value || !sheet.value || ranges.value.length !== 1) return
  try {
    const range = ranges.value[0]!, data = sheetClipboardContent(captureSheetClipboard(workbook.value,
      { unitId: workbook.value.id!, sheetId: sheet.value.id, range: { startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn } },
      { copyType: 'copy', userId: props.userId, revision: props.revision }))
    event.clipboardData.setData('text/plain', data.plain); event.clipboardData.setData('text/html', data.html)
  } catch (reason) { report(reason) }
}
function copyDocument(transfer: DataTransfer, cut: boolean): void {
  if (cut || !props.canCopy || !scopedDocument.value) return
  try {
    if (!documentClipboardPermissions(scopedDocument.value, selection.value, permission.value, [...selectedDocumentImages.value]).copy) return
    const data = documentSelectionClipboardData(scopedDocument.value, selection.value, [...selectedDocumentImages.value])
    transfer.setData('text/plain', data.text); if (data.html) transfer.setData('text/html', data.html)
  } catch (reason) { report(reason) }
}
function openSheetLink(key: string): void {
  if (!workbook.value || !sheet.value) return
  const target = effectiveFormulaHyperlink(sheet.value.cells[key])
  if (!target) return
  const link = parseSheetHyperlinkTarget(target, workbook.value)
  if (link?.type === 'external') window.open(link.url, '_blank', 'noopener,noreferrer')
  else if (link?.type === 'internal' && historySheetRangeReadable(workbook.value, link.sheetId, link.range, props.userId)) {
    sheetId.value = link.sheetId; selectRange(link.range); void nextTick(() => sheetCanvas.value?.ensureVisible(selectedKey.value))
  }
}
function documentOperation(id: string, params?: unknown): void {
  if (id !== 'doc.operation.click-hyper-link' || !document.value) return
  const link = resolveDocumentHyperlinkOperation(document.value, id, params, permission.value)
  if (!link || link.kind !== 'link') return
  if (!link.link.target.startsWith('#')) { window.open(link.link.target, '_blank', 'noopener,noreferrer'); return }
  const target = documentHyperlinkTargetLocation(document.value, link.link.target, permission.value)
  if (target && historyDocumentSelectionReadable(document.value, target.selection, target.host, permission.value)) {
    host.value = target.host; selection.value = target.selection
    void nextTick(() => documentCanvas.value?.scrollToBlock(target.selection.focus.cellBlockId ?? target.selection.focus.blockId))
  }
}
function openStory(location: { sectionId: string; story: DocumentStoryKey }, point?: DocumentPoint): void {
  if (!DOCUMENT_STORY_KEYS.includes(location.story) || !document.value) return
  host.value = { kind: 'story', sectionId: location.sectionId, story: location.story }
  const target = point ?? (scopedDocument.value && textTargets(scopedDocument.value)[0])
  if (target) selection.value = collapsedSelection({ ...target, offset: 'offset' in target && typeof target.offset === 'number' ? target.offset : 0 })
}
function navigateNote(request: DocumentNoteCanvasNavigationRequest): void {
  if (!document.value) return
  if (request.type === 'body') { host.value = undefined; selection.value = collapsedSelection(request.point) }
  else if (request.toReference) {
    const target = documentNoteReferenceLocation(document.value, request.kind, request.noteId)
    if (!target) return
    host.value = target.host; selection.value = collapsedSelection(target.point)
  } else {
    host.value = { kind: 'note', noteKind: request.kind, noteId: request.noteId }
    const target = request.point ?? (scopedDocument.value && textTargets(scopedDocument.value)[0])
    if (target) selection.value = collapsedSelection({ ...target, offset: 'offset' in target && typeof target.offset === 'number' ? target.offset : 0 })
  }
  void nextTick(() => documentCanvas.value?.scrollToBlock(selection.value.focus.cellBlockId ?? selection.value.focus.blockId))
}
function selectDocument(next: DocumentSelection): void {
  if (document.value && historyDocumentSelectionReadable(document.value, next, host.value, permission.value)) selection.value = next
}
function selectDocumentImage(target?: DocumentImageCanvasTarget): void {
  if (!target || toRaw(target.source) !== toRaw(props.model)) { selectedDocumentImages.value = []; return }
  selectedDocumentImages.value = target.imageIds ?? [target.imageId]
}
watch([sheetId, host], () => { selectedDrawings.value = []; selectedDocumentImages.value = [] })
watch([() => props.model, () => props.userId], () => {
  error.value = ''; chartCommands.value = []
  selectedDrawings.value = []; selectedDocumentImages.value = []
  sheetId.value = workbook.value ? historyDefaultWorksheetId(workbook.value, props.userId) : ''
  inspectedSlicerId.value = ''; selectCell('A1'); chooseHost('')
}, { immediate: true })
watch(() => props.location, async location => {
  if (!location) return
  if (location.kind === 'sheet' && workbook.value) {
    const model = workbook.value
    if (!readableSheets.value.some(item => item.id === location.sheetId)) return
    let range = location.range
    if (!range && location.objectId) {
      const scene = createSheetDrawingScene(model, location.sheetId, { canEdit: () => false })
      const object = scene.objects.find(item => item.ref.id === location.objectId)
      if (object && historyDrawingReadable(model, location.sheetId, scene, object.ref, props.userId)) {
        range = sheetDrawingRefAffectedRanges(model, location.sheetId, [object.ref])[0]
      }
    }
    if (range && !historySheetRangeReadable(model, location.sheetId, range, props.userId)) return
    if (sheetId.value !== location.sheetId && !range) selectCell('A1')
    sheetId.value = location.sheetId
    if (range) {
      selectRange(range)
      await nextTick()
      if (props.location === location) sheetCanvas.value?.ensureVisible(selectedKey.value)
    }
  } else if (location.kind === 'document' && document.value) {
    if (location.selection && !historyDocumentSelectionReadable(document.value, location.selection, location.host, permission.value)) return
    host.value = location.host
    if (location.selection) selectDocument(location.selection)
    await nextTick(); documentCanvas.value?.scrollToBlock(location.blockId)
  }
}, { immediate: true })
</script>

<template>
  <div class="history-canvas" :style="{ background: token.colorBgLayout, borderColor: token.colorBorderSecondary }">
    <Alert v-if="error" type="error" :message="error" show-icon closable @close="error = ''" />
    <Form layout="inline" class="history-canvas-controls">
      <FormItem v-if="workbook" label="工作表"><Select v-model:value="sheetId" :options="readableSheets.map(item => ({ value: item.id, label: item.name + (worksheetHiddenState(item) === 1 ? '（隐藏）' : '') }))" :style="{ minWidth: '150px' }" /></FormItem>
      <FormItem v-else label="内容区"><Select :value="hostValue" :options="hostOptions" :style="{ minWidth: '180px' }" @update:value="value => { if (typeof value === 'string') chooseHost(value) }" /></FormItem>
      <Tag>版本 {{ revision }} · 只读</Tag>
    </Form>
    <Form v-if="slicerData.controls.value.length" layout="inline" class="history-canvas-controls">
      <FormItem label="切片器数据"><Select v-model:value="inspectedSlicerId" allow-clear :options="slicerData.controls.value.map(control => ({ value: control.model.id, label: control.model.caption ?? control.model.id }))" :style="{ minWidth: '150px' }" /></FormItem>
      <Space v-if="inspectedSlicer?.memberWindow"><Button :disabled="historySlicerPageStart(inspectedSlicer, -1) === undefined" @click="stepSlicer(-1)">上一组</Button><span>{{ inspectedSlicer.memberWindow.total ? inspectedSlicer.memberWindow.start + 1 : 0 }} / {{ inspectedSlicer.memberWindow.total }}</span><Button :disabled="historySlicerPageStart(inspectedSlicer, 1) === undefined" @click="stepSlicer(1)">下一组</Button></Space>
      <Button v-if="inspectedSlicer?.dataStatus?.error" @click="slicerData.retry(inspectedSlicer.model.id)">重新读取</Button>
    </Form>
    <div v-if="workbook && sheet && workbookView" class="history-sheet-host">
      <SpreadsheetCanvas ref="sheetCanvas" :key="sheet.id" class="history-spreadsheet" :read-only="true" :sheet="sheet" :workbook-id="workbook.id" :workbook-revision="revision"
        :drawing-scene="drawingScene" :selected-drawing-refs="selectedDrawings" :ole-files="readOfficeOleResource(workbook).files" :sparkline-sheets="renderSheets" :sparkline-metadata="workbook.metadata" :selected-key="selectedKey"
        :selected-range="[selectedKey]" :selected-ranges="ranges" :editing-key="null" edit-value="" :zoom="zoom" :current-user-id="userId"
        :overlay-commands="chartCommands" :slicers="slicerData.controls.value" @slicer-window="value => slicerData.request(value.slicerId, value.start, value.count)" @slicer-retry="slicerData.retry"
        @select-cell="selectCell" @extend-selection="extendSelection" @select-header="selectHeader"
        @selection-end="value => { if (!value.canceled) { ranges = value.ranges; selectedKey = value.key } }" @copy="copySheet" @open-hyperlink="openSheetLink"
        @select-drawing="refs => selectedDrawings = refs">
        <template #overlay="{ geometry, viewport, focusGrid }">
          <OfficeOleSheetOverlay v-if="attachmentStudio && workbook.id && drawingScene && sourceSheet" :studio="attachmentStudio" :unit-id="workbook.id" :sheet="sourceSheet" :scene="drawingScene"
            :geometry="geometry" :viewport="viewport" :selected="selectedDrawings" :active="true" @focus="focusGrid" @notify="message => error = message" />
        </template>
      </SpreadsheetCanvas>
      <ChartOverlay :key="sheet.id" :workbook="workbookView" :chart-themes="studio?.chartThemes" :active-sheet-id="sheet.id" :zoom="zoom" :read-only="true" :restore-focus-allowed="false"
        :drawing-order="drawingOrder" :drawing-visible="drawingVisible" :drawing-selectable="() => false"
        @overlay-commands="chartCommands = $event" />
    </div>
    <DocumentCanvasViewport v-else-if="document" ref="documentCanvas" class="history-document-host" :studio="attachmentStudio" :model="document" :chart-themes="studio?.chartThemes" :selection="selection" :selected-image-ids="selectedDocumentImages" :zoom="zoom" :host="host"
      :inspection-host="host" :permission-context="permission" :story-readonly="true" :stories-enabled="true" :table-floating-toolbar="false"
      :shape-toolbar-visible="false" :search-matches="highlights" @update:selection="selectDocument" @clipboard-copy="copyDocument" @image-selection="selectDocumentImage" @notify="message => error = message"
      @operation="documentOperation" @open-story="openStory" @close-story="chooseHost('')" @note-navigation="navigateNote" />
  </div>
</template>

<style scoped>
.history-canvas { min-width: 0; height: 100%; display: flex; flex-direction: column; overflow: hidden; border: 1px solid; }
.history-canvas-controls { padding: 8px 12px; flex: none; }
.history-sheet-host { position: relative; min-height: 0; flex: 1; overflow: hidden; }
.history-spreadsheet { height: 100%; }
.history-document-host { flex: 1; min-height: 0; }
</style>
