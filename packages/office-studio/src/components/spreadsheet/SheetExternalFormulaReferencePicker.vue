<script setup lang="ts">
import { computed, onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import { Alert, Button, Form, FormItem, Input, Modal, Select, Spin, Tooltip, Upload } from 'antdv-next'
import { FolderOpen } from 'lucide-vue-next'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { parseExternalWorkbookFile } from '../../api/sheet-external-link-commands.ts'
import { canSelectSheetExternalFormulaRange, captureSheetExternalFormulaRange, readSheetExternalFormulaPreview, sheetExternalFormulaSources, sheetExternalFormulaSourceSheets } from '../../api/sheet-formula-external-references.ts'
import { sheetExternalFormulaFilename, type SheetExternalFormulaRange } from '../../features/sheet-workbench/sheet-formula-external-reference.ts'
import { sheetFormulaPickedAddress } from '../../features/sheet-workbench/sheet-formula-reference-pick.ts'
import { parseSheetAddress } from '../../features/sheet-workbench/sheet-workbench.ts'
import type { ExcelSheetView } from '../../services/excelViewAdapter.ts'
import type { GridRange } from '../../rendering/spreadsheet/layout.ts'
import { useSheetMenuComposition } from './use-sheet-menu-composition.ts'
import SpreadsheetCanvas from './SpreadsheetCanvas.vue'

const props = defineProps<{ open: boolean; studio: OfficeStudio; targetId: string; owner: string
  sources: ReturnType<typeof sheetExternalFormulaSources>; direction: 'ltr' | 'rtl' }>()
const emit = defineEmits<{ select: [pick: SheetExternalFormulaRange, range: GridRange]; cancel: []; closed: [] }>()
const sourceId = ref<string>(), sheetId = ref<string>(), address = ref('')
const ime = useSheetMenuComposition()
const { composing } = ime
const source = computed(() => props.sources.find(item => item.id === sourceId.value))
const sourceSheets = computed(() => {
  const selected = source.value
  return selected ? sheetExternalFormulaSourceSheets(selected.studio, selected.workbook) : []
})
const sheet = computed(() => sourceSheets.value.find(item => item.id === sheetId.value))
const view = shallowRef<ExcelSheetView>()
const loading = ref(false), submitting = ref(false), error = ref('')
const importing = shallowRef<AbortController>()
const importError = ref('')
const request = ref(0)
watch([() => props.open, () => props.owner, () => props.studio, () => props.targetId, () => props.studio.currentUserId], () => {
  const task = importing.value
  importing.value = undefined; task?.abort(); importError.value = ''
}, { flush: 'sync' })
function discardPicker() {
  ++request.value
  const task = importing.value
  importing.value = undefined
  task?.abort()
  ime.reset()
  view.value = undefined
  submitting.value = false
}
function cancel() {
  discardPicker()
  emit('cancel')
}
onBeforeUnmount(discardPicker)

watch([() => props.open, source, () => props.sources], ([open, next], [wasOpen, previous]) => {
  if (!open) {
    sourceId.value = undefined; ime.reset()
  } else if (!next) {
    sourceId.value = props.sources[0]?.id
  } else if (!wasOpen || next.id !== previous?.id) {
    sheetId.value = sourceSheets.value.find(item => item.id === next.workbook.activeSheetId)?.id ?? sourceSheets.value[0]?.id
  }
})
watch(sourceSheets, sheets => {
  if (!sheets.some(item => item.id === sheetId.value)) sheetId.value = sheets[0]?.id
})
watch([() => props.open, () => props.owner, source, sheet, () => props.studio.currentUserId],
  async ([open, owner, selected, next, userId], _previous, onCleanup) => {
  const version = ++request.value, studio = props.studio, workbook = selected?.workbook
  ime.reset()
  view.value = undefined; address.value = ''; error.value = ''; submitting.value = false
  loading.value = Boolean(open && workbook && next)
  if (!open || !workbook || !next || !selected) return
  let sourceRevision: number, sourceGeneration: number, permissionGeneration: number
  let active = true
  onCleanup(() => { active = false })
  const assertSnapshot = () => {
    const currentPermissionGeneration = selected.studio.getWorkbookProtectionPermissionGeneration(selected.unitId)
    if (!active || version !== request.value || !props.open || props.owner !== owner || props.studio !== studio || studio.currentUserId !== userId
      || selected.studio.isDisposed || selected.studio.currentUserId !== userId || selected.studio.getWorkbookModel(selected.unitId) !== workbook
      || selected.studio.getWorkbookRevision(selected.unitId) !== sourceRevision
      || selected.studio.editor.history.captureSavepoint(selected.unitId).generation !== sourceGeneration
      || currentPermissionGeneration !== permissionGeneration
      || sheet.value !== next) throw new Error('源工作表或权限已改变，请重新选取。')
  }
  const current = () => {
    assertSnapshot()
    selected.assertCurrent?.()
    selected.studio.assertContentReadAllowed(selected.unitId)
    selected.studio.assertCanCopyContent(selected.unitId)
    selected.studio.assertCanViewWorksheet(selected.unitId, next.id)
    assertSnapshot()
  }
  try {
    sourceRevision = selected.studio.getWorkbookRevision(selected.unitId)
    sourceGeneration = selected.studio.editor.history.captureSavepoint(selected.unitId).generation
    permissionGeneration = selected.studio.getWorkbookProtectionPermissionGeneration(selected.unitId)
    const result = await readSheetExternalFormulaPreview(workbook, next, userId, current)
    current()
    view.value = result
  } catch (reason) {
    if (version === request.value) error.value = reason instanceof Error ? reason.message : '无法显示源工作表。'
  } finally {
    if (version === request.value) loading.value = false
  }
}, { flush: 'sync' })

const selected = computed(() => {
  const parsed = view.value && parseSheetAddress(address.value, view.value)
  if (!parsed) return undefined
  const rangeType = /^\d+:\d+$/u.test(parsed.address) ? 1 : /^[A-Z]+:[A-Z]+$/u.test(parsed.address) ? 2 : 0
  return { ...parsed, range: { ...parsed.range, rangeType } as GridRange }
})
function modelRange(range: GridRange) {
  return { startRow: range.startRow, endRow: range.rangeType === 2 ? 1_048_575 : range.endRow,
    startCol: range.startColumn, endCol: range.rangeType === 1 ? 16_383 : range.endColumn }
}
function canSelect(range: GridRange): boolean {
  const selected = source.value, next = sheet.value
  const version = request.value
  if (!props.open || !view.value || !selected || !next) return false
  try {
    selected.assertCurrent?.()
    if (!canSelectSheetExternalFormulaRange(selected.studio, selected.workbook, next, modelRange(range))) return false
    selected.assertCurrent?.()
    return props.open && version === request.value && selected === source.value && next === sheet.value
  } catch { return false }
}
const selectionAllowed = computed(() => Boolean(selected.value && canSelect(selected.value.range)))
const canvas = computed(() => ({ owner: JSON.stringify([props.owner, sourceId.value, sheetId.value, request.value]), guides: [], replacing: -1, canSelect }))
function pick(owner: string, range: GridRange): void {
  if (!props.open || submitting.value || importing.value || composing.value || owner !== canvas.value.owner) return
  if (!canSelect(range) || owner !== canvas.value.owner) return
  address.value = sheetFormulaPickedAddress(range)
  error.value = ''
}

function openSource(file: File): false {
  if (!props.open || importing.value || submitting.value || composing.value) return false
  const studio = props.studio, targetId = props.targetId, owner = props.owner, revision = studio.getWorkbookRevision(targetId)
  const target = studio.getWorkbookModel(targetId), history = studio.editor.history.units[targetId]
  const generation = studio.editor.history.captureSavepoint(targetId).generation
  const task = new AbortController(), { signal } = task, user = studio.currentUserId
  const current = () => importing.value === task && props.open && props.studio === studio && !studio.isDisposed
    && props.targetId === targetId && props.owner === owner && studio.activeWorkbookId === targetId && studio.editor.state.activeKind === 'workbook'
    && studio.getWorkbookRevision(targetId) === revision && studio.currentUserId === user
    && studio.getWorkbookModel(targetId) === target && studio.editor.history.units[targetId] === history
    && studio.editor.history.captureSavepoint(targetId).generation === generation
  importing.value = task; importError.value = ''
  void (async () => {
    try {
      const filename = sheetExternalFormulaFilename(file.name).toLowerCase()
      const assertUniqueName = () => {
        if (props.sources.some(source => source.studio !== studio && source.filename.toLowerCase() === filename)) {
          throw new Error('已获授权的源工作簿使用同一文件名。')
        }
        for (const id of studio.getWorkbookIds()) {
          const name = studio.getWorkbookModel(id)?.name
          if (!name) continue
          let existing: string
          try { existing = sheetExternalFormulaFilename(name).toLowerCase() } catch { continue }
          if (existing === filename) throw new Error('已经打开同名工作簿。请选择已打开的源簿，或先为本地文件使用不同文件名。')
        }
      }
      assertUniqueName()
      const model = await parseExternalWorkbookFile(file, { signal, unitId: targetId, baseRevision: revision, isCurrent: current },
        () => studio.createParserClient())
      if (!current()) return
      assertUniqueName()
      // A source opened for picking joins this Studio without changing the author's active unit.
      const opened = studio.createWorkbook({ ...model, id: undefined, name: file.name }, false)
      if (current()) sourceId.value = opened.id
    } catch (reason) {
      if (current()) importError.value = reason instanceof Error ? reason.message : '无法打开源工作簿。'
    } finally {
      if (importing.value === task) importing.value = undefined
    }
  })()
  return false
}

async function submit(): Promise<void> {
  const range = selected.value?.range, reference = source.value, next = sheet.value, studio = props.studio
  if (!props.open || !range || !reference || !next || composing.value || submitting.value || importing.value) return
  const version = request.value, owner = props.owner, target = props.targetId, capturedAddress = address.value
  const current = () => {
    if (!props.open || version !== request.value || props.studio !== studio || props.owner !== owner || props.targetId !== target
      || source.value?.id !== reference.id || source.value.workbook !== reference.workbook || sheet.value !== next
      || address.value !== capturedAddress || composing.value) {
      throw new Error('公式或源区域已改变，请重新选取。')
    }
  }
  submitting.value = true; error.value = ''
  try {
    if (!canSelect(range)) throw new Error('当前用户不能选取这个源区域。')
    current()
    const receipt = await captureSheetExternalFormulaRange(studio, target, reference.id, next.id, modelRange(range), current)
    current()
    emit('select', receipt, range)
  } catch (reason) {
    if (props.open && version === request.value) error.value = reason instanceof Error ? reason.message : '无法选取源区域。'
  } finally {
    if (version === request.value) submitting.value = false
  }
}
function submitFromAddress(event: KeyboardEvent): void {
  if (event.defaultPrevented || ime.blocked(event)) return
  event.preventDefault()
  void submit()
}
</script>

<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="open" title="选择外部工作簿引用" ok-text="插入引用" cancel-text="取消" :width="860"
    :keyboard="!composing" :mask="{ closable: false }" :focusable="{ focusTriggerAfterClose: false }"
    :confirm-loading="submitting" :ok-button-props="{ disabled: !selectionAllowed || composing || Boolean(importing) }"
    root-class="sheet-external-formula-picker" destroy-on-hidden @ok="submit" @cancel="cancel" >
    <Form class="reference-fields" layout="vertical" :dir="direction" @submit.prevent>
      <FormItem label="源工作簿">
        <div class="source-file">
          <Select v-model:value="sourceId" aria-label="源工作簿" :disabled="submitting || Boolean(importing)"
            :options="sources.map(source => ({ value: source.id, label: source.filename }))" />
          <Tooltip title="打开源工作簿">
            <Upload accept=".xlsx,.xlsm,.xlsb,.xls,.ods,.xml" :show-upload-list="false" :before-upload="openSource"
              :disabled="submitting || Boolean(importing) || composing">
              <Button aria-label="打开源工作簿" :loading="Boolean(importing)" :disabled="submitting || composing"><FolderOpen :size="15" /></Button>
            </Upload>
          </Tooltip>
        </div>
      </FormItem>
      <FormItem label="源工作表">
        <Select v-model:value="sheetId" aria-label="源工作表" :disabled="submitting || Boolean(importing)"
          :options="sourceSheets.map(sheet => ({ value: sheet.id, label: sheet.name }))" />
      </FormItem>
      <FormItem label="引用区域">
        <Input :key="request" v-model:value="address" aria-label="引用区域" placeholder="A1:B3" :disabled="!view || submitting || Boolean(importing)"
          @compositionstart="ime.start" @compositionend="ime.end" @keydown.esc="ime.blocked($event) && $event.stopPropagation()" @press-enter="submitFromAddress" />
      </FormItem>
    </Form>
    <Alert v-if="error || importError || selected && !selectionAllowed" type="error" show-icon
      :title="error || importError || '当前用户不能选取这个源区域。'" />
    <div class="reference-canvas" :dir="direction" @contextmenu.capture.stop.prevent>
      <Spin v-if="loading" class="reference-loading" />
      <SpreadsheetCanvas v-else-if="view" :key="canvas.owner" :sheet="view" :zoom="100" read-only
        :current-user-id="studio.currentUserId" :editing-key="null" edit-value=""
        :selected-key="selectionAllowed ? selected?.anchor ?? 'A1' : 'A1'" :selected-range="[]"
        :selected-ranges="selectionAllowed && selected ? [selected.range] : []"
        :formula-reference-pick="canvas" @formula-reference="pick" />
    </div>
  </Modal>
</template>

<style scoped>
.reference-fields { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)) minmax(100px, .55fr); gap: 12px; }
.reference-fields :deep(.ant-form-item) { min-width: 0; margin-block-end: 12px; }
.source-file { display: flex; gap: 6px; align-items: center; }
.source-file :deep(.ant-select) { flex: 1; min-width: 0; }
.source-file :deep(.ant-btn) { display: inline-grid; place-items: center; padding-inline: 8px; }
.reference-canvas { display: flex; flex-direction: column; min-width: 0; block-size: clamp(150px, 48vh, 520px); }
.reference-loading { margin: auto; }
@media (max-width: 520px) {
  .reference-fields { grid-template-columns: 1fr; gap: 0; }
  .reference-fields :deep(.ant-form-item) { margin-block-end: 6px; }
}
</style>
