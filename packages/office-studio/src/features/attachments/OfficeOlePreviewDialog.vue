<script setup lang="ts">
import { computed, defineAsyncComponent, ref, watch } from 'vue'
import { Alert, Button, Modal, Select, Spin, theme } from 'antdv-next'
import { Save } from 'lucide-vue-next'
import type { OfficeOleRuntime } from './office-ole-runtime'
import { OFFICE_OLE_COMMANDS } from './office-ole-commands'
import type { OfficeStudio } from '../../api/office-studio'
import OfficeHistoryCanvas from '../history/views/OfficeHistoryCanvas.vue'
import { toExcelWorkbookView } from '../../services/excelViewAdapter'
import type { SheetClipboardPermissionEvaluator } from '../sheet-workbench/sheet-clipboard-capabilities'

const props = defineProps<{ runtime: OfficeOleRuntime; studio: OfficeStudio; unitId: string }>()
const emit = defineEmits<{ focus: [] }>()
const ExcelWorkbench = defineAsyncComponent(() => import('../../components/ExcelWorkbench.vue'))
const DocumentWorkbench = defineAsyncComponent(() => import('../../components/DocumentWorkbench.vue'))
const { token } = theme.useToken(), zoom = ref(100)
// The runtime is shared by cached workbenches; only its source unit owns the dialog.
const preview = computed(() => props.runtime.previewState.value?.target.unitId === props.unitId ? props.runtime.previewState.value : undefined)
const loading = computed(() => props.runtime.previewLoading.value?.target.unitId === props.unitId ? props.runtime.previewLoading.value : undefined)
const editing = computed(() => preview.value?.kind === 'edit-workbook' || preview.value?.kind === 'edit-document' ? preview.value : undefined)
const workbook = computed(() => editing.value?.kind === 'edit-workbook' ? editing.value.studio.getWorkbookModel(editing.value.unitId) : undefined)
const document = computed(() => editing.value?.kind === 'edit-document' ? editing.value.studio.getDocumentModel(editing.value.unitId) : undefined)
const workbookView = computed(() => workbook.value && toExcelWorkbookView(workbook.value))
const editor = ref<{ save(): void | Promise<void> }>(), failure = ref(''), discardOpen = ref(false)
const saving = computed(() => props.runtime.previewSaving.value)
const open = computed({ get: () => !!preview.value || !!loading.value, set: value => { if (!value) close() } })
const canCopy = computed(() => {
  const current = preview.value
  if (current?.kind !== 'office' || !current.canCopy) return false
  try { current.studio.assertCanCopyContent(current.model.id!); return true } catch { return false }
})
const clipboardPermission: SheetClipboardPermissionEvaluator = request => request.point !== 'copy' || editing.value?.canCopy === true
watch(() => editing.value?.unitId, () => { failure.value = ''; discardOpen.value = false })

function guardCopy(event: ClipboardEvent): void {
  const current = editing.value
  if (!current) return
  try { current.studio.assertCanCopyContent(current.unitId) }
  catch { event.preventDefault(); event.stopPropagation() }
}

function keydown(event: KeyboardEvent): void {
  if (!editing.value || !(event.ctrlKey || event.metaKey) || event.altKey || event.isComposing
    || event.defaultPrevented || event.key.toLowerCase() !== 's') return
  event.preventDefault()
  void editor.value?.save()
}

function close(): void {
  const current = editing.value
  if (saving.value) return
  if (current?.studio.editor.history.isDirty(current.unitId)) discardOpen.value = true
  else props.runtime.closePreview()
}

async function save(): Promise<void> {
  const current = editing.value
  if (!current || saving.value) return
  failure.value = ''
  try {
    await props.studio.executeCommand(current.kind === 'edit-document' ? OFFICE_OLE_COMMANDS.saveDocument : OFFICE_OLE_COMMANDS.saveWorkbook, current.target)
    if (editing.value?.unitId === current.unitId) failure.value = '附件尚未保存。'
  } catch (error) {
    if (editing.value?.unitId === current.unitId) failure.value = error instanceof Error ? error.message : '附件保存失败。'
  }
}
</script>

<template>
  <Modal v-model:open="open" :title="preview?.name ?? loading?.name ?? '附件预览'" :width="1200" centered :footer="null"
    :mask-closable="!editing" :closable="{ disabled: saving, afterClose: () => emit('focus') }" :keyboard="!saving && !discardOpen"
    :destroy-on-hidden="true" :focus-trigger-after-close="false" :styles="{ body: { padding: 0 } }">
    <div class="office-ole-preview" :style="{ background: token.colorBgContainer }" data-office-ole-preview data-office-embedding-boundary
      @keydown.stop="keydown" @copy.capture="guardCopy" @cut.capture="guardCopy">
      <div v-if="loading" class="office-ole-loading" role="status"><Spin /><span>{{ loading.editing ? '正在打开嵌入附件…' : '正在读取并准备附件预览…' }}</span><Button @click="close">取消</Button></div>
      <template v-else-if="editing">
        <div class="office-ole-preview-controls office-ole-editor-actions">
          <Button size="small" type="primary" :loading="saving" :disabled="!editor" @click="editor?.save()"><template #icon><Save :size="14" /></template>保存到宿主</Button>
          <Button size="small" :disabled="saving" @click="close">关闭</Button>
        </div>
        <Alert v-if="failure" type="error" show-icon :message="failure" />
        <ExcelWorkbench v-if="workbookView && workbook" :key="editing.unitId" ref="editor" class="office-ole-workbench" :model-value="workbookView" :studio-workbook-model="workbook"
          :studio="editing.studio" :can-undo="editing.studio.editor.canUndo" :can-redo="editing.studio.editor.canRedo" :clipboard-permission="clipboardPermission"
          @update:model-value="editing.studio.editor.replaceWorkbookFromView($event, editing.studio.regionalSettings.region.value)"
          @save="save" @undo="editing.studio.undo('workbook', editing.unitId)" @redo="editing.studio.redo('workbook', editing.unitId)"
          @notify="failure = $event.message" />
        <DocumentWorkbench v-else-if="document" :key="editing.unitId" ref="editor" class="office-ole-workbench"
          :model-value="document" :file-name="document.name" :studio="editing.studio" :show-header="false"
          :permission-user-id="editing.studio.currentUserId" :permission-admin-user-id="editing.studio.permissionAdminUserId"
          :can-undo="editing.studio.editor.canUndo" :can-redo="editing.studio.editor.canRedo"
          @update:model-value="editing.studio.editor.replaceDocumentFromView($event)" @save="save"
          @undo="editing.studio.undo('document', editing.unitId)" @redo="editing.studio.redo('document', editing.unitId)" @notify="failure = $event" />
      </template>
      <template v-else-if="preview?.kind === 'office'">
        <div class="office-ole-preview-controls"><Select v-model:value="zoom" aria-label="附件预览缩放" :options="[50, 75, 100, 125, 150, 200].map(value => ({ value, label: `${value}%` }))" /></div>
        <OfficeHistoryCanvas :key="preview.model.id" :model="preview.model" :studio="preview.studio" :revision="0"
          :user-id="preview.studio.currentUserId" :permission-admin-user-id="preview.studio.permissionAdminUserId" :zoom="zoom" :can-copy="canCopy" />
      </template>
      <iframe v-else-if="preview?.kind === 'pdf'" class="office-ole-native-preview" :src="preview.url" :title="preview.name" />
      <div v-else-if="preview?.kind === 'image'" class="office-ole-image-preview"><img :src="preview.url" :alt="preview.name" /></div>
    </div>
  </Modal>
  <Modal v-model:open="discardOpen" title="放弃嵌入附件的修改？" ok-text="放弃修改" cancel-text="继续编辑"
    :mask-closable="false" @ok="runtime.closePreview()" />
</template>

<style scoped>
.office-ole-preview { height: min(72vh, 760px); min-height: 260px; display: flex; flex-direction: column; overflow: hidden; }
.office-ole-loading { margin: auto; display: flex; gap: 12px; align-items: center; }
.office-ole-preview-controls { padding: 6px 12px; flex: none; }
.office-ole-editor-actions { display: flex; justify-content: flex-end; gap: 8px; }
.office-ole-workbench { flex: 1; min-height: 0; }
.office-ole-preview :deep(.history-canvas) { flex: 1; min-height: 0; }
.office-ole-native-preview { width: 100%; height: 100%; border: 0; }
.office-ole-image-preview { flex: 1; overflow: auto; display: grid; place-items: center; }
.office-ole-image-preview img { max-width: 100%; max-height: 100%; object-fit: contain; }
</style>
