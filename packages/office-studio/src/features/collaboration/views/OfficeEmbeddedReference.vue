<script setup lang="ts">
import { Alert, Button, Space, Tag } from 'antdv-next'
import { computed, ref } from 'vue'
import { FDocument } from '../../../api/facade'
import type { DocumentModel } from '../../../domain/model'
import ExcelWorkbench from '../../../components/ExcelWorkbench.vue'
import DocumentWorkbench from '../../../components/DocumentWorkbench.vue'
import { toExcelWorkbookView } from '../../../services/excelViewAdapter'
import type { OfficeEmbeddedView } from '../office-server-plugin'
import { useOfficePresence, useOfficeServerViewBlocked } from '../office-server-store'

const props = defineProps<{ view: Extract<OfficeEmbeddedView, { mode: 'reference' }> }>()
const { studio, plugin } = props.view
const childId = props.view.embedding.childId
const editor = studio.editor
const policy = computed(() => plugin?.state.policies[childId])
const connection = computed(() => plugin?.state.connections[childId])
const canView = computed(() => plugin ? policy.value?.capabilities.view === true : props.view.active.value)
const canSave = computed(() => props.view.active.value && (plugin ? policy.value?.capabilities.edit === true : !!props.view.save))
const workbook = computed(() => props.view.kind === 'workbook' ? studio.getWorkbookModel(childId) : undefined)
const workbookView = computed(() => workbook.value ? toExcelWorkbookView(workbook.value) : undefined)
const document = computed(() => props.view.kind === 'document' ? studio.getDocumentModel(childId) : undefined)
const documentApi = props.view.kind === 'document' ? new FDocument(studio, childId) : undefined
const { cursors } = useOfficePresence(studio, () => childId)
const viewBlocked = useOfficeServerViewBlocked(studio, () => childId)
const saving = ref(false), error = ref('')

function documentChanged(model: DocumentModel): void {
  editor.replaceDocumentFromView(model)
}
function history(action: 'undo' | 'redo'): void {
  error.value = ''
  try { studio[action](props.view.kind, childId) }
  catch (reason) { error.value = reason instanceof Error ? reason.message : '子文档撤销或重做失败。' }
}
async function save(): Promise<void> {
  if (saving.value) return
  saving.value = true
  error.value = ''
  try { if (plugin) await plugin.flush(childId); else await props.view.save?.() }
  catch (reason) { error.value = reason instanceof Error ? reason.message : '子文档同步失败。' }
  finally { saving.value = false }
}
function keydown(event: KeyboardEvent): void {
  if (event.defaultPrevented || event.isComposing || event.altKey || !(event.ctrlKey || event.metaKey)) return
  if (event.key.toLowerCase() === 's') {
    event.preventDefault()
    if (canSave.value) void save()
  }
}
</script>

<template>
  <div class="embedded-office" data-office-embedded-editor @keydown="keydown">
    <Space wrap class="embedded-controls">
      <Tag v-if="plugin">已确认版本 {{ connection?.serverRevision ?? 0 }}</Tag>
      <Tag v-else>{{ studio.isReadOnly ? '只读引用' : editor.history.isDirty(childId) ? '子文档有未保存修改' : '本地引用' }}</Tag>
      <Tag v-if="connection?.pendingCount">待同步 {{ connection.pendingCount }} 项</Tag>
      <Button size="small" :loading="saving" :disabled="!canSave" @click="save">{{ plugin ? '同步子文档' : '保存子文档副本' }}</Button>
    </Space>
    <Alert v-if="error || connection?.error" type="error" show-icon :message="error || connection?.error?.message" />
    <template v-if="canView && !viewBlocked">
      <ExcelWorkbench v-if="workbookView" class="embedded-workbench" :model-value="workbookView" :studio="studio"
        :remote-presence="cursors" :can-undo="editor.canUndo" :can-redo="editor.canRedo"
        @update:model-value="editor.replaceWorkbookFromView($event, studio.regionalSettings.region.value)"
        @undo="history('undo')" @redo="history('redo')" />
      <DocumentWorkbench v-else-if="document && documentApi" class="embedded-workbench" :model-value="document" :document-api="documentApi" :studio="studio"
        :permission-user-id="studio.currentUserId" :permission-admin-user-id="studio.permissionAdminUserId"
        :remote-presence="cursors" :can-undo="editor.canUndo" :can-redo="editor.canRedo"
        @update:model-value="documentChanged" @undo="history('undo')" @redo="history('redo')" @save="save" />
    </template>
    <Alert v-else type="warning" show-icon message="当前账户无法查看此来源文档。" />
  </div>
</template>

<style scoped>
.embedded-office { display: flex; flex-direction: column; height: 100%; min-height: 0; }
.embedded-controls { flex: none; min-height: 32px; }
.embedded-workbench { flex: 1; min-height: 0; }
</style>
