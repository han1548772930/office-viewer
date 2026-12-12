<script setup lang="ts">
import { computed, onUnmounted, ref, shallowRef, watch } from 'vue'
import { Alert, Button, Drawer, Form, FormItem, Input, Select } from 'antdv-next'
import type { OfficeStudio } from '../../api/office-studio'
import type { SheetWorksheetProtectionRule } from '../../domain/model'
import { cloneModel } from '../../domain/serialization.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { createWorksheetProtectionRule, formatProtectionUserIds } from '../../features/sheet-protection/range-protection'
import { captureSheetProtectionUiHost, type SheetProtectionStandaloneContext, type SheetProtectionUiHost } from './sheet-protection-ui-host.ts'

const props = withDefaults(defineProps<{
  open: boolean
  studio?: OfficeStudio
  workbookId: string
  sheetId: string
  rule?: SheetWorksheetProtectionRule
  active?: boolean
  standalone?: SheetProtectionStandaloneContext
}>(), { active: true })
const emit = defineEmits<{ 'update:open': [value: boolean]; applied: []; 'restore-focus': [] }>()

const description = ref('')
const editState = ref<'onlyMe' | 'designedUserCanEdit'>('onlyMe')
const viewState = ref<'othersCanView' | 'noOneElseCanView'>('othersCanView')
const allowedUsers = ref('')
const error = ref('')
const busy = ref(false)
const composing = ref(false)
const host = shallowRef<SheetProtectionUiHost>()
const original = shallowRef<SheetWorksheetProtectionRule>()
const hostRevision = ref(0)
const editingExisting = computed(() => Boolean(original.value))
const canManage = computed(() => {
  hostRevision.value
  const target = host.value
  if (!target?.current() || original.value && original.value.ownerUserId !== target.userId) return false
  const permissions = target.permissions()
  return original.value ? permissions.manageProtect : permissions.createProtect
})
const canApply = computed(() => !busy.value && !composing.value && canManage.value)
const editOptions = [
  { label: '仅所有者可以编辑', value: 'onlyMe' },
  { label: '指定用户可以编辑', value: 'designedUserCanEdit' },
]
const viewOptions = [
  { label: '其他用户可以查看', value: 'othersCanView' },
  { label: '仅所有者可以查看', value: 'noOneElseCanView' },
]

function close(restoreFocus = true) {
  if (restoreFocus && composing.value) return
  const focusAllowed = restoreFocus && !!host.value?.sameTarget()
  host.value?.revoke(); host.value = undefined; emit('update:open', false)
  if (focusAllowed) emit('restore-focus')
}
watch(() => [props.open, props.studio, props.workbookId, props.sheetId, props.active, props.standalone?.workbook(),
  props.standalone?.workbook().activeSheetId, props.standalone?.userId()] as const, ([open]) => {
  if (!open) { host.value?.revoke(); host.value = undefined; return }
  if (host.value) {
    hostRevision.value++
    if (!host.value.sameTarget()) close(false)
    else if (!busy.value && !host.value.current()) error.value = '工作表已变化，请关闭并重新打开保护设置。'
    return
  }
  host.value = captureSheetProtectionUiHost({ studio: () => props.studio, workbookId: () => props.workbookId,
    sheetId: () => props.sheetId, active: () => props.open && props.active !== false }, props.standalone)
  if (!host.value) { close(false); return }
  original.value = host.value.sheet.worksheetProtection ? cloneModel(host.value.sheet.worksheetProtection) : undefined
  const rule = original.value
  description.value = rule?.description ?? ''
  editState.value = rule?.editState ?? 'onlyMe'
  viewState.value = rule?.viewState ?? 'othersCanView'
  allowedUsers.value = rule?.allowedUserIds.join(', ') ?? ''
  error.value = ''
}, { immediate: true, flush: 'sync' })
watch(() => props.studio, (studio, _previous, onCleanup) => {
  if (!studio) return
  const changed = studio.events.addEvent('CommandExecuted', () => {
    hostRevision.value++
    if (!busy.value && host.value && !host.value.current()) {
      if (!host.value.sameTarget()) close(false)
      else error.value = '工作表已变化，请关闭并重新打开保护设置。'
    }
  })
  const disposed = studio.events.addEvent('WorkbookDisposed', event => { if (event.workbookId === host.value?.unitId) close(false) })
  const permission = studio.events.addEvent('ContentReadPermissionChanged', ({ unitId }) => {
    if (unitId === host.value?.unitId) close(false)
  })
  onCleanup(() => { changed.dispose(); disposed.dispose(); permission.dispose() })
}, { immediate: true })
onUnmounted(() => host.value?.revoke())

function apply() {
  error.value = ''
  const target = host.value
  if (!target || !canApply.value) return
  busy.value = true
  try {
    target.assertCurrent()
    const allowedUserIds = editState.value === 'onlyMe' ? [] : formatProtectionUserIds(allowedUsers.value)
    const input = { description: description.value, editState: editState.value, viewState: viewState.value, allowedUserIds }
    const created = createWorksheetProtectionRule(input, target.userId)
    const rule = original.value ? { ...created, id: original.value.id, permissionId: original.value.permissionId } : created
    if (original.value && original.value.ownerUserId !== target.userId) throw new Error('只有工作表保护创建者可以修改该保护。')
    const changed = target.execute('sheet.command.add-worksheet-protection', { rule })
    const updated = target.getModel()?.sheets.find(sheet => sheet.id === target.sheetId)?.worksheetProtection
    if (!changed && !equivalentModelData(updated, rule)) throw new Error('保护设置没有应用，草稿已保留。')
    emit('applied')
    close()
  } catch (reason) {
    error.value = reason instanceof Error ? reason.message : '无法保存工作表保护设置。'
  } finally {
    busy.value = false
  }
}

function remove() {
  const target = host.value, rule = original.value
  if (!rule || !target || !canApply.value) return
  error.value = ''
  busy.value = true
  try {
    target.assertCurrent()
    target.execute('sheet.command.delete-worksheet-protection', {})
    if (target.getModel()?.sheets.find(sheet => sheet.id === target.sheetId)?.worksheetProtection) throw new Error('工作表保护没有移除。')
    emit('applied')
    close()
  } catch (reason) {
    error.value = reason instanceof Error ? reason.message : '无法移除工作表保护。'
  } finally {
    busy.value = false
  }
}
</script>

<template>
  <Drawer :open="open" :title="editingExisting ? '工作表保护设置' : '保护工作表'" placement="right" :size="330" :mask="false"
    :keyboard="!busy && !composing" :closable="{ disabled: busy || composing }" :focusable="{ focusTriggerAfterClose: false }" @close="close()">
    <Form :model="{ description, editState, viewState, allowedUsers }" layout="vertical" class="worksheet-protection-form" @finish="apply" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem label="说明">
        <Input v-model:value="description" :maxlength="255" :disabled="busy || !canManage" aria-label="工作表保护说明" />
      </FormItem>
      <FormItem label="允许编辑" name="worksheet-edit-state">
        <Select v-model:value="editState" :options="editOptions" :disabled="busy || !canManage" aria-label="工作表编辑权限" />
      </FormItem>
      <FormItem v-if="editState === 'designedUserCanEdit'" label="允许编辑的用户 ID">
        <Input v-model:value="allowedUsers" placeholder="以逗号或空格分隔" :disabled="busy || !canManage" aria-label="允许编辑的用户 ID" />
      </FormItem>
      <FormItem label="查看权限" name="worksheet-view-state">
        <Select v-model:value="viewState" :options="viewOptions" :disabled="busy || !canManage" aria-label="工作表查看权限" />
      </FormItem>
      <Alert v-if="original && !canManage" type="info" :message="`该工作表由 ${original.ownerUserId} 保护，当前权限不能修改设置。`" />
      <Alert v-if="error" type="error" :message="error" role="alert" />
      <Button v-if="editingExisting" type="text" danger :disabled="busy || !canManage" @click="remove">移除工作表保护</Button>
    </Form>
    <template #footer>
      <div class="worksheet-protection-actions">
        <Button :disabled="busy || composing" @click="close()">取消</Button>
        <Button type="primary" :disabled="!canApply" :loading="busy" @click="apply">{{ editingExisting ? '保存设置' : '启用保护' }}</Button>
      </div>
    </template>
  </Drawer>
</template>

<style scoped>
.worksheet-protection-actions { display: flex; justify-content: flex-end; gap: 8px; }
.worksheet-protection-form { display: flex; flex-direction: column; gap: 10px; }
.worksheet-protection-form :deep(.ant-form-item) { margin-bottom: 0; }
</style>
