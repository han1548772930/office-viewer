<script setup lang="ts">
import { computed, inject, onUnmounted, ref, shallowRef, useId, watch } from 'vue'
import { Button, Form, FormItem, Input, Modal, Select, theme } from 'antdv-next'
import type { OfficeStudio } from '../../api/office-studio'
import type { CellRange, SheetProtectionEditState, SheetProtectionViewState, SheetRangeProtectionRule } from '../../domain/model'
import { cloneModel } from '../../domain/serialization.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { createSheetRangeProtectionRule, formatProtectionRange, formatProtectionUserIds, normalizeProtectionRanges,
  parseProtectionRanges, validateSheetRangeProtectionRule } from '../../features/sheet-protection/range-protection'
import { captureSheetProtectionUiHost, type SheetProtectionStandaloneContext, type SheetProtectionUiHost } from './sheet-protection-ui-host.ts'
import { OfficeTranslatorKey } from '../../i18n/office-i18n.ts'

const props = withDefaults(defineProps<{ open: boolean; studio?: OfficeStudio; workbookId: string; sheetId: string; sourceRange: string;
  sourceRanges?: readonly CellRange[]; startNew?: boolean; active?: boolean; createAllowed?: boolean; manageAllowed?: boolean;
  standalone?: SheetProtectionStandaloneContext }>(), { active: true, createAllowed: true, manageAllowed: true })
const emit = defineEmits<{ 'update:open': [value: boolean]; applied: []; 'restore-focus': [] }>()
const t = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const controlId = useId()
const { token } = theme.useToken()

const editStates = computed<Array<{ label: string; value: SheetProtectionEditState }>>(() => [
  { label: t('sheet.protection.edit.onlyMe', '仅我可以编辑'), value: 'onlyMe' },
  { label: t('sheet.protection.edit.designedUserCanEdit', '指定用户可以编辑'), value: 'designedUserCanEdit' },
])
const viewStates = computed<Array<{ label: string; value: SheetProtectionViewState }>>(() => [
  { label: t('sheet.protection.view.othersCanView', '其他用户可以查看'), value: 'othersCanView' },
  { label: t('sheet.protection.view.noOneElseCanView', '仅我可以查看'), value: 'noOneElseCanView' },
])
const rules = ref<SheetRangeProtectionRule[]>([])
const selectedId = ref<string>()
const rangeText = ref('')
const sourceAtOpen = ref('')
const rangeComposing = ref(false)
const host = shallowRef<SheetProtectionUiHost>()
const hostRevision = ref(0)
const description = ref('')
const editState = ref<SheetProtectionEditState>('onlyMe')
const viewState = ref<SheetProtectionViewState>('othersCanView')
const allowedUsers = ref('')
const message = ref('')
const busy = ref(false)
const selectedRule = computed(() => rules.value.find(rule => rule.id === selectedId.value))
const isOwner = computed(() => !selectedRule.value || selectedRule.value.ownerUserId === host.value?.userId)
const canEditDraft = computed(() => { hostRevision.value; return isOwner.value && !!host.value?.current()
  && (selectedRule.value ? props.manageAllowed !== false : props.createAllowed !== false) })
const canApply = computed(() => !busy.value && !rangeComposing.value && canEditDraft.value)

const capture = () => captureSheetProtectionUiHost({ studio: () => props.studio, workbookId: () => props.workbookId,
  sheetId: () => props.sheetId, active: () => props.open && props.active !== false }, props.standalone)
function close(restoreFocus = true) {
  if (restoreFocus && rangeComposing.value) return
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
    else if (!busy.value && !host.value.current()) message.value = t('sheet.protection.stale', '工作表已变化，请关闭并重新打开保护设置。')
    return
  }
  host.value = capture()
  if (!host.value) { close(false); return }
  sourceAtOpen.value = props.sourceRanges?.length ? normalizeProtectionRanges(props.sourceRanges).map(formatProtectionRange).join(', ')
    : props.sourceRange
  rules.value = cloneModel(host.value.sheet.rangeProtectionRules ?? [])
  loadDraft(props.startNew ? undefined : rules.value.find(rule => rule.id === selectedId.value) ?? rules.value[0])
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
  onCleanup(() => { changed.dispose(); disposed.dispose() })
}, { immediate: true })
onUnmounted(() => host.value?.revoke())

function loadDraft(rule?: SheetRangeProtectionRule) {
  selectedId.value = rule?.id
  rangeText.value = rule ? rule.ranges.map(formatProtectionRange).join(', ') : sourceAtOpen.value
  description.value = rule?.description ?? ''
  editState.value = rule?.editState ?? 'onlyMe'
  viewState.value = rule?.viewState ?? 'othersCanView'
  allowedUsers.value = rule?.allowedUserIds.join(', ') ?? ''
  message.value = ''
}

function beginNewRule() {
  if (busy.value || rangeComposing.value || props.createAllowed === false) return
  loadDraft()
}

function apply() {
  message.value = ''
  const target = host.value
  if (!target || busy.value || rangeComposing.value) return
  if (!isOwner.value) { message.value = t('sheet.protection.owner-only', '只有保护规则创建者可以修改该规则。'); return }
  busy.value = true
  try {
    target.assertCurrent()
    if (selectedRule.value && props.manageAllowed === false) throw new Error(t('sheet.protection.manage-denied', '当前用户没有管理保护规则的权限。'))
    if (!selectedRule.value && props.createAllowed === false) throw new Error(t('sheet.protection.create-denied', '当前用户没有创建保护规则的权限。'))
    const ranges = parseProtectionRanges(rangeText.value, target.sheet.name)
    const userIds = formatProtectionUserIds(allowedUsers.value)
    if (editState.value === 'designedUserCanEdit' && userIds.length === 0) throw new Error(t('sheet.protection.user-required', '请至少填写一个允许编辑的用户 ID。'))
    const rule = selectedRule.value ? validateSheetRangeProtectionRule({
        ...selectedRule.value,
        ranges,
        description: description.value.trim(),
        editState: editState.value,
        viewState: viewState.value,
        allowedUserIds: userIds,
      }) : createSheetRangeProtectionRule({
        ranges,
        description: description.value.trim(),
        editState: editState.value,
        viewState: viewState.value,
        allowedUserIds: userIds,
      }, ranges, target.userId)
    const changed = target.execute('sheet.command.set-range-protection', { rule })
    const model = target.getModel(), updated = model?.sheets.find(sheet => sheet.id === target.sheetId)
      ?.rangeProtectionRules?.find(candidate => candidate.id === rule.id)
    if (!changed && !equivalentModelData(updated, rule)) throw new Error(t('sheet.protection.save-canceled', '保护设置没有应用，草稿已保留。'))
    emit('applied')
    if (target.sameTarget()) {
      target.revoke(); host.value = capture(); hostRevision.value++
      rules.value = cloneModel(model?.sheets.find(sheet => sheet.id === target.sheetId)?.rangeProtectionRules ?? [])
      loadDraft(updated)
    } else close()
  } catch (reason) {
    message.value = reason instanceof Error ? reason.message : t('sheet.protection.save-failed', '范围保护规则未能保存。')
  } finally { busy.value = false }
}

function removeRule() {
  const rule = selectedRule.value
  const target = host.value
  if (!rule || !target || !canApply.value) return
  message.value = ''
  busy.value = true
  try {
    target.assertCurrent()
    target.execute('sheet.command.remove-range-protection', { ruleId: rule.id })
    const model = target.getModel(), next = model?.sheets.find(sheet => sheet.id === target.sheetId)?.rangeProtectionRules ?? []
    if (next.some(candidate => candidate.id === rule.id)) throw new Error(t('sheet.protection.remove-canceled', '保护规则没有移除。'))
    emit('applied')
    if (target.sameTarget()) {
      target.revoke(); host.value = capture(); hostRevision.value++
      rules.value = cloneModel(next); loadDraft(rules.value[0])
    } else close()
  } catch (reason) {
    message.value = reason instanceof Error ? reason.message : t('sheet.protection.remove-failed', '无法移除范围保护规则。')
  } finally { busy.value = false }
}
</script>

<template>
  <Modal :open="open" :title="t('sheet.protection.title', '范围保护')" :ok-text="t('sheet.protection.save-rule', '保存规则')" :ok-button-props="{ disabled: !canApply }" :cancel-text="t('common.close', '关闭')" :confirm-loading="busy" :keyboard="!rangeComposing" :mask="{ closable: !busy && !rangeComposing }" :focus-trigger-after-close="false" :width="620" @ok="apply" @cancel="close()">
    <div class="protection-panel">
      <aside class="protection-list" :aria-label="t('sheet.protection.existing-rules', '现有保护规则')">
        <Button type="text" block :disabled="busy || rangeComposing || createAllowed === false" :class="{ 'is-selected': !selectedRule }" @click="beginNewRule">{{ t('sheet.protection.current-selection', '保护当前选区') }}</Button>
        <Button
          v-for="rule in rules"
          :key="rule.id"
          type="text"
          block
          :class="{ 'is-selected': rule.id === selectedId }"
          :aria-pressed="rule.id === selectedId"
          :disabled="busy || rangeComposing"
          @click="loadDraft(rule)"
        >
          <span>{{ rule.description || rule.ranges.map(formatProtectionRange).join(', ') }}</span>
        </Button>
        <p v-if="!rules.length" class="protection-empty">{{ t('sheet.protection.none', '当前工作表没有保护规则') }}</p>
      </aside>
      <Form :model="{ range: rangeText, description, editState, allowedUsers, viewState }" layout="vertical" class="protection-form" :aria-label="t('sheet.protection.title', '保护规则设置')" @compositionstart="rangeComposing = true" @compositionend="rangeComposing = false">
        <FormItem name="range" :label="t('sheet.protection.range', '应用区域')">
          <Input v-model:value="rangeText" :disabled="busy || !canEditDraft" :aria-label="t('sheet.protection.range-aria', '保护应用区域')" @compositionstart="rangeComposing = true" @compositionend="rangeComposing = false" />
        </FormItem>
        <FormItem name="description" :label="t('sheet.protection.description', '说明')">
          <Input v-model:value="description" :aria-label="t('sheet.protection.description', '保护说明')" :maxlength="255" :disabled="busy || !canEditDraft" />
        </FormItem>
        <FormItem name="editState" :label="t('sheet.protection.edit-permission', '允许编辑')" :html-for="controlId + '-edit'">
          <Select :id="controlId + '-edit'" v-model:value="editState" :options="editStates" :aria-label="t('sheet.protection.edit-permission', '保护编辑权限')" :disabled="busy || !canEditDraft" />
        </FormItem>
        <FormItem v-if="editState === 'designedUserCanEdit'" name="allowedUsers" :label="t('sheet.protection.allowed-users', '允许编辑的用户 ID')">
          <Input v-model:value="allowedUsers" :aria-label="t('sheet.protection.allowed-users', '允许编辑的用户 ID')" :placeholder="t('sheet.protection.users-placeholder', '以逗号或空格分隔')" :disabled="busy || !canEditDraft" />
        </FormItem>
        <FormItem name="viewState" :label="t('sheet.protection.view-permission', '查看权限')" :html-for="controlId + '-view'">
          <Select :id="controlId + '-view'" v-model:value="viewState" :options="viewStates" :aria-label="t('sheet.protection.view-permission', '保护查看权限')" :disabled="busy || !canEditDraft" />
        </FormItem>
        <p v-if="selectedRule && !isOwner" class="protection-readonly">{{ t('sheet.protection.created-by', `此规则由 ${selectedRule.ownerUserId} 创建，你只能查看。`).replace('{id}', selectedRule.ownerUserId) }}</p>
        <p v-if="message" class="protection-error" role="alert">{{ message }}</p>
        <Button v-if="selectedRule" type="text" danger :disabled="!canApply" @click="removeRule">{{ t('sheet.protection.remove', '移除所选保护规则') }}</Button>
      </Form>
    </div>
  </Modal>
</template>

<style scoped>
.protection-panel { display: grid; grid-template-columns: minmax(180px, .8fr) minmax(260px, 1.2fr); gap: 16px; min-height: 310px; }
.protection-list { display: flex; min-width: 0; flex-direction: column; align-items: stretch; gap: 4px; padding-inline-end: 10px; border-inline-end: 1px solid v-bind('token.colorBorderSecondary'); }
.protection-list :deep(.ant-btn) { justify-content: flex-start; min-height: 32px; height: auto; padding: 5px 8px; text-align: start; white-space: normal; }
.protection-list :deep(.ant-btn.is-selected) { background: v-bind('token.colorPrimaryBg'); color: v-bind('token.colorPrimary'); }
.protection-list :deep(.ant-btn span) { overflow-wrap: anywhere; }
.protection-empty { margin: 8px 4px; color: v-bind('token.colorTextSecondary'); font-size: 12px; }
.protection-form { display: flex; min-width: 0; flex-direction: column; gap: 12px; }
.protection-form :deep(.ant-form-item) { margin-bottom: 0; }
.protection-readonly { margin: 0; color: v-bind('token.colorTextSecondary'); font-size: 12px; }
.protection-error { margin: 0; color: v-bind('token.colorError'); font-size: 12px; }
@media (max-width: 560px) { .protection-panel { grid-template-columns: minmax(0, 1fr); } .protection-list { max-height: 130px; overflow: auto; padding: 0 0 10px; border-inline-end: 0; border-bottom: 1px solid v-bind('token.colorBorderSecondary'); } }
</style>
