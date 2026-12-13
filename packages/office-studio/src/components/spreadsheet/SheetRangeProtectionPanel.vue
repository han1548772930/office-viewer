<script setup lang="ts">
import { computed, inject, onUnmounted, ref, shallowRef, watch } from 'vue'
import { Button, Drawer, Form, FormItem, Input, Segmented, theme, Tooltip } from 'antdv-next'
import { Pencil, Trash2 } from 'lucide-vue-next'
import type { OfficeStudio } from '../../api/office-studio'
import type { CellRange, SheetProtectionEditState, SheetProtectionViewState, SheetRangeProtectionRule } from '../../domain/model'
import { cloneModel } from '../../domain/serialization.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { SHEET_SET_PROTECTION_COMMAND } from '../../features/sheet-protection/sheet-protection-replacement.ts'
import { createWorksheetProtectionRule, createSheetRangeProtectionRule, formatProtectionRange, normalizeProtectionRanges,
  protectionDraftRanges, validateSheetRangeProtectionRule } from '../../features/sheet-protection/range-protection'
import { captureSheetProtectionUiHost, type SheetProtectionStandaloneContext, type SheetProtectionUiHost } from './sheet-protection-ui-host.ts'
import { isWholeSheetProtection, protectionEntryAccess, sheetProtectionList, type SheetProtectionListItem } from '../../features/sheet-protection/sheet-protection-list.ts'
import { OfficeTranslatorKey } from '../../i18n/office-i18n.ts'

import SheetProtectionMemberFields from './SheetProtectionMemberFields.vue'

const props = withDefaults(defineProps<{ open: boolean; studio?: OfficeStudio; workbookId: string; sheetId: string; sourceRange: string;
  initialRuleId?: string; sourceRanges?: readonly CellRange[]; startNew?: boolean; active?: boolean; createAllowed?: boolean; manageAllowed?: boolean;
  standalone?: SheetProtectionStandaloneContext }>(), { active: true, createAllowed: true, manageAllowed: true })
const emit = defineEmits<{ 'update:open': [value: boolean]; applied: []; 'restore-focus': []; preview: [item?: SheetProtectionListItem]; navigate: [item: SheetProtectionListItem] }>()
const t = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const { token } = theme.useToken()

const rules = ref<SheetRangeProtectionRule[]>([])
const selectedId = ref<string>()
const detail = ref(false)
const scope = ref<'current' | 'all'>('current')
const hovered = shallowRef<SheetProtectionListItem>()
const focused = shallowRef<SheetProtectionListItem>()
const rangeText = ref('')
const sourceAtOpen = ref('')
const rangeComposing = ref(false)
const host = shallowRef<SheetProtectionUiHost>()
const hostRevision = ref(0)
const description = ref('')
const editState = ref<SheetProtectionEditState>('onlyMe')
const viewState = ref<SheetProtectionViewState>('othersCanView')
const allowedUsers = ref<string[]>([])
const picking = ref(false)
const message = ref('')
const busy = ref(false)
const selectedRule = computed(() => rules.value.find(rule => rule.id === selectedId.value))
const isOwner = computed(() => !selectedRule.value || selectedRule.value.ownerUserId === host.value?.userId)
const canEditDraft = computed(() => {
  hostRevision.value
  const target = host.value
  if (!isOwner.value || !target?.current() || target.studio?.isReadOnly) return false
  const permissions = target.permissions()
  return selectedRule.value ? props.manageAllowed && permissions.manageProtect : props.createAllowed && permissions.createProtect
})
const canApply = computed(() => !busy.value && !picking.value && !rangeComposing.value && canEditDraft.value)
function resolveDraft(target: SheetProtectionUiHost) {
  const ranges = protectionDraftRanges(rangeText.value, target.sheet, selectedRule.value?.id)
  const whole = isWholeSheetProtection(ranges, target.sheet)
  if (whole && selectedRule.value && (!props.createAllowed || !target.permissions().createProtect)) {
    throw new Error(t('sheet.protection.create-denied', '当前用户没有创建保护规则的权限。'))
  }
  return { ranges, whole }
}
const rangeError = computed(() => {
  if (!detail.value || rangeComposing.value || !canEditDraft.value || !host.value) return undefined
  if (!rangeText.value.trim()) return t('sheet.protection.empty-range', '范围不能为空')
  try { resolveDraft(host.value) } catch (reason) {
    return reason instanceof Error ? reason.message : t('sheet.protection.invalid-range', '请输入有效的保护区域。')
  }
  return undefined
})
const canSave = computed(() => canApply.value && !rangeError.value && (editState.value === 'onlyMe' || !!allowedUsers.value.length))

const capture = () => captureSheetProtectionUiHost({ studio: () => props.studio, workbookId: () => props.workbookId,
  sheetId: () => props.sheetId, active: () => props.open && props.active !== false }, props.standalone)
const entries = computed(() => {
  hostRevision.value
  const target = host.value
  if (!target?.current() || detail.value) return []
  return sheetProtectionList(target.model.sheets, target.sheetId, scope.value === 'all', target.userId, (sheetId, ranges) => {
    try {
      target.studio?.assertCanViewWorksheet(target.unitId, sheetId)
      for (const range of ranges) target.studio?.assertCanViewRange(target.unitId, sheetId, range)
      return true
    } catch { return false }
  })
})
const entryAccess = computed(() => {
  const target = host.value
  if (!target || !entries.value.length) return new Map()
  const sheets = new Map(target.model.sheets.map(sheet => [sheet.id, sheet]))
  const manage = props.manageAllowed && target.permissions().manageProtect && !target.studio?.isReadOnly
  return new Map(entries.value.map(item => [item, protectionEntryAccess(sheets.get(item.sheetId), item, target.userId, manage)]))
})
function clearPreview() {
  hovered.value = undefined
  focused.value = undefined
  emit('preview')
}
watch([hovered, focused, entries], () => {
  const item = hovered.value ?? focused.value
  emit('preview', item && item.sheetId === props.sheetId && entries.value.includes(item) ? item : undefined)
})
function showList() {
  if (busy.value || rangeComposing.value || picking.value) return
  detail.value = false
  message.value = ''
}
function openEntry(item: SheetProtectionListItem) {
  if (!host.value?.current() || busy.value || !entries.value.includes(item)) return
  clearPreview()
  if (item.sheetId !== props.sheetId || item.kind === 'worksheet') { emit('navigate', item); return }
  const rule = rules.value.find(value => value.id === item.ruleId && value.permissionId === item.permissionId)
  if (rule) loadDraft(rule)
}
function close(restoreFocus = true) {
  if (restoreFocus && (rangeComposing.value || picking.value)) return
  rangeComposing.value = false
  clearPreview()
  picking.value = false
  const focusAllowed = restoreFocus && !!host.value?.sameTarget()
  host.value?.revoke(); host.value = undefined; emit('update:open', false)
  if (focusAllowed) emit('restore-focus')
}
watch(() => [props.open, props.studio, props.workbookId, props.sheetId, props.active, props.standalone?.workbook(),
  props.standalone?.workbook().activeSheetId, props.standalone?.userId()] as const, ([open]) => {
  if (!open) { picking.value = false; rangeComposing.value = false; clearPreview(); host.value?.revoke(); host.value = undefined; return }
  if (host.value) {
    hostRevision.value++
    if (!host.value.sameTarget()) close(false)
    else if (!busy.value && !host.value.current()) message.value = t('sheet.protection.stale', '工作表已变化，请关闭并重新打开保护设置。')
    return
  }
  message.value = ''
  rangeComposing.value = false
  host.value = capture()
  if (!host.value) { close(false); return }
  sourceAtOpen.value = props.sourceRanges?.length ? normalizeProtectionRanges(props.sourceRanges).map(formatProtectionRange).join(', ')
    : props.sourceRange
  rules.value = cloneModel(host.value.sheet.rangeProtectionRules ?? [])
  scope.value = 'current'
  const initial = props.initialRuleId && rules.value.find(rule => rule.id === props.initialRuleId)
  if (props.startNew) loadDraft()
  else if (initial) loadDraft(initial)
  else detail.value = false
}, { immediate: true, flush: 'sync' })
watch(() => props.studio, (studio, _previous, onCleanup) => {
  if (!studio) return
  const changed = studio.events.addEvent('CommandExecuted', () => {
    hostRevision.value++
    if (!busy.value && host.value && !host.value.current()) {
      if (!host.value.sameTarget()) close(false)
      else message.value = t('sheet.protection.stale', '工作表已变化，请关闭并重新打开保护设置。')
    }
  })
  const disposed = studio.events.addEvent('WorkbookDisposed', event => { if (event.workbookId === host.value?.unitId) close(false) })
  const permission = studio.events.addEvent('ContentReadPermissionChanged', ({ unitId }) => {
    if (host.value?.unitId === unitId) close(false)
  })
  onCleanup(() => { changed.dispose(); disposed.dispose(); permission.dispose() })
}, { immediate: true })
onUnmounted(() => { clearPreview(); host.value?.revoke() })

function loadDraft(rule?: SheetRangeProtectionRule) {
  clearPreview()
  detail.value = true
  selectedId.value = rule?.id
  rangeText.value = rule ? rule.ranges.map(formatProtectionRange).join(', ') : sourceAtOpen.value
  description.value = rule?.description ?? ''
  editState.value = rule?.editState ?? 'onlyMe'
  viewState.value = rule?.viewState ?? 'othersCanView'
  allowedUsers.value = [...(rule?.allowedUserIds ?? [])]
  message.value = ''
}

function beginNewRule() {
  if (busy.value || rangeComposing.value || props.createAllowed === false) return
  loadDraft()
}

function refreshList(target: SheetProtectionUiHost) {
  if (host.value !== target) return
  clearPreview()
  emit('applied')
  if (host.value !== target) return
  if (!target.sameTarget()) { close(false); return }
  target.revoke()
  host.value = capture()
  hostRevision.value++
  if (!host.value) { close(false); return }
  rules.value = cloneModel(host.value.sheet.rangeProtectionRules ?? [])
  selectedId.value = undefined
  detail.value = false
}

function apply() {
  message.value = ''
  const target = host.value
  if (!target || !detail.value || !canSave.value) return
  if (!isOwner.value) { message.value = t('sheet.protection.owner-only', '只有保护规则创建者可以修改该规则。'); return }
  busy.value = true
  try {
    target.assertCurrent()
    if (selectedRule.value && props.manageAllowed === false) throw new Error(t('sheet.protection.manage-denied', '当前用户没有管理保护规则的权限。'))
    if (!selectedRule.value && props.createAllowed === false) throw new Error(t('sheet.protection.create-denied', '当前用户没有创建保护规则的权限。'))
    const { ranges, whole } = resolveDraft(target)
    const userIds = editState.value === 'onlyMe' ? [] : [...allowedUsers.value]
    if (editState.value === 'designedUserCanEdit' && userIds.length === 0) throw new Error(t('sheet.protection.user-required', '请至少填写一个允许编辑的用户 ID。'))
    const fields = { description: description.value.trim(), editState: editState.value, viewState: viewState.value, allowedUserIds: userIds }
    const rule = whole ? createWorksheetProtectionRule(fields, target.userId)
      : selectedRule.value ? validateSheetRangeProtectionRule({ ...selectedRule.value, ...fields, ranges })
        : createSheetRangeProtectionRule({ ...fields, ranges }, ranges, target.userId)
    const changed = whole && selectedRule.value
      ? target.execute(SHEET_SET_PROTECTION_COMMAND, { rule, oldRule: cloneModel(selectedRule.value) })
      : target.execute(whole ? 'sheet.command.add-worksheet-protection' : 'sheet.command.set-range-protection', { rule })
    const sheet = target.getModel()?.sheets.find(sheet => sheet.id === target.sheetId)
    const updated = whole ? sheet?.worksheetProtection : sheet?.rangeProtectionRules?.find(candidate => candidate.id === rule.id)
    if (!changed && !equivalentModelData(updated, rule)) throw new Error(t('sheet.protection.save-canceled', '保护设置没有应用，草稿已保留。'))
    scope.value = 'current'
    refreshList(target)
  } catch (reason) {
    message.value = reason instanceof Error ? reason.message : t('sheet.protection.save-failed', '范围保护规则未能保存。')
  } finally { busy.value = false }
}

function removeRule(entry?: SheetProtectionListItem) {
  const target = host.value
  if (!target?.current() || busy.value || rangeComposing.value || !props.manageAllowed || !target.permissions().manageProtect || target.studio?.isReadOnly) return
  if (entry && (!entries.value.includes(entry) || !entryAccess.value.get(entry)?.manageable)) return
  const item = entry ?? sheetProtectionList([target.sheet], target.sheetId, false, target.userId, () => true)
    .find(item => item.kind === 'range' && item.ruleId === selectedRule.value?.id && item.permissionId === selectedRule.value?.permissionId)
  if (!item || (!entry && (!detail.value || !canApply.value))) return
  const peer = item.sheetId === target.sheetId ? undefined : captureSheetProtectionUiHost({ studio: () => props.studio,
    workbookId: () => props.workbookId, sheetId: () => item.sheetId, active: () => host.value === target && target.current() }, props.standalone)
  const owner = item.sheetId === target.sheetId ? target : peer
  if (!owner) return
  message.value = ''
  busy.value = true
  try {
    target.assertCurrent()
    owner.assertCurrent()
    if (!protectionEntryAccess(owner.sheet, item, owner.userId, owner.permissions().manageProtect)?.manageable) return
    owner.studio?.assertCanViewWorksheet(owner.unitId, owner.sheetId)
    for (const range of item.ranges) owner.studio?.assertCanViewRange(owner.unitId, owner.sheetId, range)
    clearPreview()
    const changed = item.kind === 'worksheet' ? owner.execute('sheet.command.delete-worksheet-protection', {})
      : owner.execute('sheet.command.remove-range-protection', { ruleId: item.ruleId })
    const sheet = owner.getModel()?.sheets.find(sheet => sheet.id === item.sheetId)
    if (!changed || !sheet || (item.kind === 'worksheet' ? sheet.worksheetProtection : sheet.rangeProtectionRules?.some(rule => rule.id === item.ruleId))) {
      throw new Error(t('sheet.protection.remove-canceled', '保护规则没有移除。'))
    }
    refreshList(target)
  } catch (reason) {
    if (host.value === target) message.value = reason instanceof Error ? reason.message : t('sheet.protection.remove-failed', '无法移除保护规则。')
  } finally { peer?.revoke(); busy.value = false }
}
</script>

<template>
  <Drawer :open="open" :title="t('sheet.protection.title', '范围保护')" placement="right" :size="330" :mask="false"
    :keyboard="!busy && !picking && !rangeComposing" :closable="{ disabled: busy || picking || rangeComposing }" :focusable="{ focusTriggerAfterClose: false }" @close="close()">
    <aside v-if="!detail" class="protection-list" :aria-label="t('sheet.protection.existing-rules', '现有保护规则')">
      <Segmented v-model:value="scope" block :options="[{ label: '当前工作表', value: 'current' }, { label: '全部工作表', value: 'all' }]" @change="clearPreview" />
      <div v-for="item in entries" :key="JSON.stringify([item.sheetId, item.kind, item.ruleId, item.permissionId])" class="protection-row"
        @mouseenter="hovered = item" @mouseleave="hovered = undefined" @focusin="focused = item" @focusout="focused = undefined">
        <Button class="protection-open" type="text" :disabled="busy" @click="openEntry(item)">
          <span class="protection-rule">
            <Tooltip :title="item.label"><strong>{{ item.label }}</strong></Tooltip>
            <span class="protection-owner"><Tooltip :title="item.owner"><span>{{ item.owner }}</span></Tooltip>
              <span>{{ entryAccess.get(item)?.editable && !studio?.isReadOnly ? t('sheet.protection.can-edit', '我可以编辑') : t('sheet.protection.cannot-edit', '我不可以编辑') }}</span>
            </span>
            <Tooltip v-if="item.description" :title="item.description"><span>{{ item.description }}</span></Tooltip>
          </span>
        </Button>
        <template v-if="entryAccess.get(item)?.manageable">
          <Tooltip :title="t('sheet.protection.edit-entry', '编辑')"><Button type="text" size="small" :aria-label="`${t('sheet.protection.edit-entry', '编辑')} ${item.label}`" :disabled="busy" @click="openEntry(item)">
            <template #icon><Pencil :size="14" /></template>
          </Button></Tooltip>
          <Tooltip :title="t('sheet.protection.delete-entry', '删除')"><Button type="text" danger size="small" :aria-label="`${t('sheet.protection.delete-entry', '删除')} ${item.label}`" :disabled="busy" @click="removeRule(item)">
            <template #icon><Trash2 :size="14" /></template>
          </Button></Tooltip>
        </template>
      </div>
      <p v-if="!entries.length" class="protection-empty">{{ scope === 'all' ? '没有可查看的保护规则' : t('sheet.protection.none', '当前工作表没有保护规则') }}</p>
    </aside>
    <div v-else class="protection-panel">
      <Form :model="{ range: rangeText, description, editState, allowedUsers, viewState }" layout="vertical" class="protection-form" :aria-label="t('sheet.protection.title', '保护规则设置')" @compositionstart="rangeComposing = true" @compositionend="rangeComposing = false">
        <FormItem name="range" :validate-status="rangeError ? 'error' : undefined" :help="rangeError" :label="t('sheet.protection.range', '应用区域')">
          <Input v-model:value="rangeText" :aria-invalid="!!rangeError" :disabled="busy || !canEditDraft" :aria-label="t('sheet.protection.range-aria', '保护应用区域')" @compositionstart="rangeComposing = true" @compositionend="rangeComposing = false" />
        </FormItem>
        <FormItem name="description" :label="t('sheet.protection.description', '说明')">
          <Input v-model:value="description" :aria-label="t('sheet.protection.description', '保护说明')" :maxlength="255" :disabled="busy || !canEditDraft" />
        </FormItem>
        <SheetProtectionMemberFields v-if="open && host" v-model:edit-state="editState" v-model:view-state="viewState" v-model:users="allowedUsers"
          :directory="host.directory" :user-id="host.userId" :disabled="busy || !canEditDraft" @picking="picking = $event" />
        <p v-if="selectedRule && !isOwner" class="protection-readonly">{{ t('sheet.protection.created-by', `此规则由 ${selectedRule.ownerUserId} 创建，你只能查看。`).replace('{id}', selectedRule.ownerUserId) }}</p>
        <Button v-if="selectedRule" type="text" danger :disabled="!canApply" @click="removeRule()">{{ t('sheet.protection.remove', '移除所选保护规则') }}</Button>
      </Form>
    </div>
    <p v-if="message" class="protection-error" role="alert">{{ message }}</p>
    <template #footer>
      <div v-if="detail" class="protection-actions">
        <Button :disabled="busy || picking || rangeComposing" @click="showList">返回规则列表</Button>
        <Button :disabled="busy || picking || rangeComposing" @click="close()">取消</Button>
        <Button type="primary" :loading="busy" :disabled="!canSave" @click="apply">{{ t('sheet.protection.save-rule', '保存规则') }}</Button>
      </div>
      <Button v-else type="primary" block :disabled="busy || createAllowed === false || !host?.current() || !!host?.sheet.worksheetProtection" @click="beginNewRule">{{ t('sheet.protection.current-selection', '保护当前选区') }}</Button>
    </template>
  </Drawer>
</template>

<style scoped>
.protection-list, .protection-rule { display: flex; min-width: 0; flex-direction: column; align-items: stretch; gap: 8px; }
.protection-row { display: flex; min-width: 0; align-items: flex-start; padding: 8px; border-radius: 6px; }
.protection-row:hover, .protection-row:focus-within { background: v-bind('token.colorFillTertiary'); }
.protection-row .protection-open { flex: 1; min-width: 0; justify-content: flex-start; height: auto; padding: 0; text-align: start; }
.protection-rule { width: 100%; color: v-bind('token.colorTextSecondary'); font-size: 12px; }
.protection-rule > *, .protection-owner > span { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.protection-owner { display: flex; gap: 8px; }
.protection-owner > span:last-child { flex-shrink: 0; }
.protection-rule strong { color: v-bind('token.colorText'); font-weight: 500; }
.protection-actions { display: flex; gap: 8px; justify-content: space-between; flex-wrap: wrap; }
.protection-empty { margin: 8px 4px; color: v-bind('token.colorTextSecondary'); font-size: 12px; }
.protection-form { display: flex; min-width: 0; flex-direction: column; gap: 12px; }
.protection-form :deep(.ant-form-item) { margin-bottom: 0; }
.protection-readonly { margin: 0; color: v-bind('token.colorTextSecondary'); font-size: 12px; }
.protection-error { margin: 0; color: v-bind('token.colorError'); font-size: 12px; }
</style>
