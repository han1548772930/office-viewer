<script setup lang="ts">
import { computed, nextTick, reactive, ref, watch } from 'vue'
import { Button, Divider, Form, FormItem, Input, Tooltip, theme, type InputRef } from 'antdv-next'
import { Check, Download, ExternalLink, Eye, FileSpreadsheet, FileText, FileUp, Pencil, Trash2, X } from 'lucide-vue-next'
import type { OfficeStudio } from '../../api/office-studio'
import { officeOleNameParts, officeOleRename } from '../../domain/office-ole-attachment'
import type { OfficeOleTarget } from './office-ole-carriers'
import { requireOfficeOleCarrier, OFFICE_OLE_COMMANDS } from './office-ole-commands'
import { readOfficeOleResource } from './office-ole-resource'
import { officeOleFor } from './office-ole-runtime'

const props = defineProps<{ studio: OfficeStudio; target: OfficeOleTarget; position: { x: number; y: number };
  viewport: { width: number; height: number }; disabled?: boolean }>()
const emit = defineEmits<{ focus: []; notify: [message: string] }>()
const { token } = theme.useToken()
const runtime = computed(() => officeOleFor(props.studio))
const capabilities = computed(() => runtime.value.capabilities(props.target))
const name = computed(() => {
  try {
    const { model, carrier } = requireOfficeOleCarrier(props.studio, props.target)
    const file = carrier.occurrence.attachmentId && readOfficeOleResource(model).files[carrier.occurrence.attachmentId]
    return carrier.occurrence.fileName ?? (file ? file.name : '附件')
  } catch { return '附件' }
})
const online = computed(() => capabilities.value.convert || capabilities.value.open)
const editAction = computed(() => capabilities.value.editDocument ? 'editDocument' : capabilities.value.editWorkbook ? 'editWorkbook' : undefined)
const editLabel = computed(() => editAction.value === 'editDocument' ? '编辑嵌入文档' : '编辑嵌入工作簿')
const width = computed(() => (capabilities.value.edit ? 159 : 79) + (online.value ? 36 : 0) + (editAction.value ? 36 : 0))
const renaming = ref(false), composing = ref(false), saving = ref(false), failure = ref(''), busy = ref<string[]>([])
const renameModel = reactive({ base: '', extension: '' }), input = ref<InputRef>()
const invalidName = computed(() => { try { officeOleRename(renameModel.base, renameModel.extension); return '' } catch (error) { return error instanceof Error ? error.message : '名称无效。' } })
const toolbarStyle = computed(() => {
  const w = renaming.value ? Math.min(360, Math.max(160, props.viewport.width - 16)) : width.value
  return { left: `${Math.max(8, Math.min(props.position.x, props.viewport.width - w - 8))}px`,
    top: `${Math.max(8, Math.min(props.position.y - 48, props.viewport.height - 48))}px`, width: `${w}px`,
    color: token.value.colorText, background: token.value.colorBgElevated, borderColor: token.value.colorBorder,
    boxShadow: token.value.boxShadowSecondary }
})
function cancelRename(): void { renaming.value = false; composing.value = false; failure.value = ''; emit('focus') }
function rename(): void {
  if (props.disabled || !capabilities.value.edit) return
  const parts = officeOleNameParts(name.value)
  renameModel.base = parts.base; renameModel.extension = parts.extension; failure.value = ''; renaming.value = true
  void nextTick(() => input.value?.focus({ cursor: 'all' }))
}
async function saveRename(): Promise<void> {
  if (composing.value || saving.value || props.disabled || !capabilities.value.edit || invalidName.value) return
  saving.value = true; failure.value = ''
  try {
    await props.studio.executeCommand(OFFICE_OLE_COMMANDS.rename, { ...props.target, baseName: renameModel.base })
    if (requireOfficeOleCarrier(props.studio, props.target).carrier.occurrence.fileName !== officeOleRename(renameModel.base, renameModel.extension))
      throw new Error('附件名称尚未保存，请重试。')
    cancelRename()
  } catch (error) { failure.value = error instanceof Error ? error.message : '附件重命名失败。' }
  finally { saving.value = false }
}
function renameKeys(event: KeyboardEvent): void {
  if (event.key === 'Enter') {
    event.preventDefault()
    if (!composing.value && !event.isComposing && event.keyCode !== 229) void saveRename()
  } else if (event.key === 'Escape' && !composing.value && !event.isComposing) { event.preventDefault(); cancelRename() }
}
async function action(action: 'preview' | 'download' | 'convert' | 'open' | 'remove' | 'editWorkbook' | 'editDocument'): Promise<void> {
  if (props.disabled || busy.value.includes(action)) return
  const allowed = action === 'remove' ? capabilities.value.edit : capabilities.value[action]
  if (!allowed) return
  busy.value = [...busy.value, action]
  try { await props.studio.executeCommand(OFFICE_OLE_COMMANDS[action], { ...props.target }) }
  catch (error) { if (!(error instanceof DOMException && error.name === 'AbortError')) emit('notify', error instanceof Error ? error.message : '附件操作失败。') }
  finally { busy.value = busy.value.filter(value => value !== action); if (!['preview', 'editWorkbook', 'editDocument'].includes(action)) emit('focus') }
}
watch(() => [props.target.unitId, props.target.carrierId, capabilities.value.edit], () => {
  renaming.value = false; composing.value = false; failure.value = ''
})
</script>

<template>
  <div class="office-ole-toolbar" :class="{ renaming }" :style="toolbarStyle" role="toolbar" :aria-label="`附件操作：${name}`"
    data-office-ole-toolbar @pointerdown.stop @dblclick.stop @keydown.stop @copy.stop @cut.stop @paste.stop>
    <Form v-if="renaming" :model="renameModel" :preserve="false" class="office-ole-rename" @finish="saveRename">
      <FormItem name="base" :validate-status="failure || invalidName ? 'error' : undefined" :help="failure || invalidName || undefined">
        <Input ref="input" v-model:value="renameModel.base" aria-label="附件名称" :suffix="renameModel.extension" :disabled="saving || disabled"
          :change-on-composing="true" @compositionstart="composing = true" @compositionend="composing = false" @keydown="renameKeys" />
      </FormItem>
      <Tooltip title="保存名称" placement="top"><Button type="text" html-type="submit" aria-label="保存附件名称" :loading="saving" :disabled="disabled || composing || !!invalidName"><Check :size="16" /></Button></Tooltip>
      <Tooltip title="取消重命名" placement="top"><Button type="text" aria-label="取消附件重命名" :disabled="saving" @click="cancelRename"><X :size="16" /></Button></Tooltip>
    </Form>
    <template v-else>
      <Tooltip v-if="editAction" :title="editLabel" placement="top"><Button type="text" :aria-label="editLabel" :disabled="disabled" :loading="busy.includes(editAction)" @click="action(editAction)"><component :is="editAction === 'editDocument' ? FileText : FileSpreadsheet" :size="16" /></Button></Tooltip>
      <Tooltip :title="capabilities.preview ? '预览' : capabilities.reason || '预览不可用'" placement="top"><Button type="text" aria-label="预览附件" :disabled="disabled || !capabilities.preview" :loading="busy.includes('preview')" @click="action('preview')"><Eye :size="16" /></Button></Tooltip>
      <Tooltip title="下载原文件" placement="top"><Button type="text" aria-label="下载附件原文件" :disabled="disabled || !capabilities.download" :loading="busy.includes('download')" @click="action('download')"><Download :size="16" /></Button></Tooltip>
      <Tooltip v-if="capabilities.convert" title="转换为在线文档" placement="top"><Button type="text" aria-label="转换附件为在线文档" :disabled="disabled" :loading="busy.includes('convert')" @click="action('convert')"><FileUp :size="16" /></Button></Tooltip>
      <Tooltip v-else-if="capabilities.open" title="打开在线文档" placement="top"><Button type="text" aria-label="打开附件在线文档" :disabled="disabled" @click="action('open')"><ExternalLink :size="16" /></Button></Tooltip>
      <template v-if="capabilities.edit">
        <Tooltip title="重命名" placement="top"><Button type="text" aria-label="重命名附件" :disabled="disabled" @click="rename"><Pencil :size="16" /></Button></Tooltip>
        <Divider orientation="vertical" />
        <Tooltip title="删除" placement="top"><Button type="text" danger aria-label="删除附件" :disabled="disabled" :loading="busy.includes('remove')" @click="action('remove')"><Trash2 :size="16" /></Button></Tooltip>
      </template>
    </template>
  </div>
</template>

<style scoped>
.office-ole-toolbar { position: absolute; z-index: 8; height: 40px; box-sizing: border-box; display: flex; align-items: center; justify-content: space-between; padding: 4px 8px; border: 1px solid; border-radius: 6px; pointer-events: auto; }
.office-ole-toolbar :deep(.ant-btn) { width: 28px; height: 28px; padding: 4px; flex: none; }
.office-ole-toolbar :deep(.ant-divider) { margin-inline: 2px; }
.office-ole-toolbar.renaming { height: auto; min-height: 40px; }
.office-ole-rename { display: flex; align-items: flex-start; gap: 4px; width: 100%; }
.office-ole-rename :deep(.ant-form-item) { margin-bottom: 0; min-width: 0; flex: 1; }
</style>
