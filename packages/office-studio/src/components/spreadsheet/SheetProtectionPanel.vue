<script setup lang="ts">
import { computed, onUnmounted, ref, shallowRef, watch } from 'vue'
import { Alert, Button, Drawer, Form, FormItem, Input } from 'antdv-next'
import type { OfficeStudio } from '../../api/office-studio'
import type { SheetWorksheetProtectionRule } from '../../domain/model'
import { cloneModel } from '../../domain/serialization.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { SHEET_SET_PROTECTION_COMMAND } from '../../features/sheet-protection/sheet-protection-replacement.ts'
import { isWholeSheetProtection } from '../../features/sheet-protection/sheet-protection-list.ts'
import { assertProtectionRangesAvailable, createSheetRangeProtectionRule, formatProtectionRange, protectionDraftRanges, createWorksheetProtectionRule } from '../../features/sheet-protection/range-protection'
import { captureSheetProtectionUiHost, type SheetProtectionStandaloneContext, type SheetProtectionUiHost } from './sheet-protection-ui-host.ts'

import SheetProtectionMemberFields from './SheetProtectionMemberFields.vue'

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
const rangeText = ref('')
const editState = ref<'onlyMe' | 'designedUserCanEdit'>('onlyMe')
const viewState = ref<'othersCanView' | 'noOneElseCanView'>('othersCanView')
const allowedUsers = ref<string[]>([])
const picking = ref(false)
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
  if (!target?.current() || target.studio?.isReadOnly || original.value && original.value.ownerUserId !== target.userId) return false
  const permissions = target.permissions()
  return original.value ? permissions.manageProtect : permissions.createProtect
})
const canApply = computed(() => !busy.value && !picking.value && !composing.value && canManage.value)
function conversionRanges(target: SheetProtectionUiHost) {
  if (!original.value) return
  const { worksheetProtection: _current, ...unprotected } = target.sheet
  const ranges = protectionDraftRanges(rangeText.value, { ...unprotected, rangeProtectionRules: [] })
  if (isWholeSheetProtection(ranges, target.sheet)) return
  assertProtectionRangesAvailable(unprotected, ranges)
  if (!target.permissions().createProtect) throw new Error('当前用户没有创建保护规则的权限。')
  return ranges
}
const rangeError = computed(() => {
  if (!host.value || !canApply.value) return
  try { conversionRanges(host.value) } catch (reason) {
    return reason instanceof Error ? reason.message : '请输入有效的保护区域。'
  }
})
const canSave = computed(() => canApply.value && !rangeError.value && (editState.value === 'onlyMe' || !!allowedUsers.value.length))

function close(restoreFocus = true) {
  if (restoreFocus && (composing.value || picking.value)) return
  composing.value = false
  picking.value = false
  const focusAllowed = restoreFocus && !!host.value?.sameTarget()
  host.value?.revoke(); host.value = undefined; emit('update:open', false)
  if (focusAllowed) emit('restore-focus')
}
watch(() => [props.open, props.studio, props.workbookId, props.sheetId, props.active, props.standalone?.workbook(),
  props.standalone?.workbook().activeSheetId, props.standalone?.userId()] as const, ([open]) => {
  if (!open) { composing.value = false; picking.value = false; host.value?.revoke(); host.value = undefined; return }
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
  const { rowCount, columnCount } = host.value.sheet
  rangeText.value = formatProtectionRange({ startRow: 0, startCol: 0, endRow: (rowCount ?? 1048576) - 1, endCol: (columnCount ?? 16384) - 1 })
  description.value = rule?.description ?? ''
  editState.value = rule?.editState ?? 'onlyMe'
  viewState.value = rule?.viewState ?? 'othersCanView'
  allowedUsers.value = [...(rule?.allowedUserIds ?? [])]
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
  if (!target || !canSave.value) return
  busy.value = true
  try {
    target.assertCurrent()
    const allowedUserIds = editState.value === 'onlyMe' ? [] : [...allowedUsers.value]
    const input = { description: description.value, editState: editState.value, viewState: viewState.value, allowedUserIds }
    const ranges = conversionRanges(target)
    const rule = ranges ? createSheetRangeProtectionRule({ ...input, ranges }, ranges, target.userId)
      : original.value ? { ...original.value, ...input, description: input.description.trim() } : createWorksheetProtectionRule(input, target.userId)
    if (original.value && original.value.ownerUserId !== target.userId) throw new Error('只有工作表保护创建者可以修改该保护。')
    const changed = ranges ? target.execute(SHEET_SET_PROTECTION_COMMAND, { rule, oldRule: original.value })
      : target.execute('sheet.command.add-worksheet-protection', { rule })
    const updatedSheet = target.getModel()?.sheets.find(sheet => sheet.id === target.sheetId)
    const updated = ranges ? updatedSheet?.rangeProtectionRules?.find(item => item.id === rule.id) : updatedSheet?.worksheetProtection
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
    :keyboard="!busy && !picking && !composing" :closable="{ disabled: busy || picking || composing }" :focusable="{ focusTriggerAfterClose: false }" @close="close()">
    <Form :model="{ description, rangeText, editState, viewState, allowedUsers }" layout="vertical" class="worksheet-protection-form" @finish="apply" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem v-if="editingExisting" label="范围" :help="rangeError" :validate-status="rangeError ? 'error' : undefined">
        <Input v-model:value="rangeText" :disabled="busy || !canManage || picking" aria-label="工作表保护范围" />
      </FormItem>
      <FormItem label="说明">
        <Input v-model:value="description" :maxlength="255" :disabled="busy || !canManage" aria-label="工作表保护说明" />
      </FormItem>
      <SheetProtectionMemberFields v-if="open && host" v-model:edit-state="editState" v-model:view-state="viewState" v-model:users="allowedUsers"
        sheet :directory="host.directory" :user-id="host.userId" :disabled="busy || !canManage" @picking="picking = $event" />
      <Alert v-if="original && !canManage" type="info" :message="`该工作表由 ${original.ownerUserId} 保护，当前权限不能修改设置。`" />
      <Alert v-if="error" type="error" :message="error" role="alert" />
      <Button v-if="editingExisting" type="text" danger :disabled="!canApply" @click="remove">移除工作表保护</Button>
    </Form>
    <template #footer>
      <div class="worksheet-protection-actions">
        <Button :disabled="busy || picking || composing" @click="close()">取消</Button>
        <Button type="primary"  :disabled="!canSave" :loading="busy" @click="apply">{{ editingExisting ? '保存设置' : '启用保护' }}</Button>
      </div>
    </template>
  </Drawer>
</template>

<style scoped>
.worksheet-protection-actions { display: flex; justify-content: flex-end; gap: 8px; }
.worksheet-protection-form { display: flex; flex-direction: column; gap: 10px; }
.worksheet-protection-form :deep(.ant-form-item) { margin-bottom: 0; }
</style>
