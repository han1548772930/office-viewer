<script setup lang="ts">
import { computed, inject, ref, watch } from 'vue'
import { Button, Form, FormItem, Input, Modal, RadioGroup, Select, Tooltip, theme } from 'antdv-next'
import type { SheetProtectionEditState, SheetProtectionViewState } from '../../domain/model'
import { OfficeTranslatorKey } from '../../i18n/office-i18n.ts'
import { addProtectionMembers } from '../../features/sheet-protection/sheet-protection-members.ts'

const props = defineProps<{ editState: SheetProtectionEditState; viewState: SheetProtectionViewState; users: string[];
  userId: string; disabled: boolean; sheet?: boolean }>()
const emit = defineEmits<{ 'update:editState': [value: SheetProtectionEditState]; 'update:viewState': [value: SheetProtectionViewState];
  'update:users': [value: string[]]; picking: [value: boolean] }>()
const t = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const { token } = theme.useToken()
const edit = computed({ get: () => props.editState, set: value => emit('update:editState', value) })
const view = computed({ get: () => props.viewState, set: value => emit('update:viewState', value) })
const editOptions = computed(() => [
  { label: t('sheet.protection.edit.onlyMe', '仅我可以编辑'), value: 'onlyMe' },
  { label: t('sheet.protection.edit.designedUserCanEdit', '指定用户可以编辑'), value: 'designedUserCanEdit' },
])
const viewOptions = computed(() => [
  { label: t('sheet.protection.view.othersCanView', '其他人可以查看'), value: 'othersCanView' },
  { label: t('sheet.protection.view.noOneElseCanView', '其他人不可以查看'), value: 'noOneElseCanView' },
])
const memberOptions = computed(() => [{ label: t('sheet.protection.member.edit', '可编辑'), value: 'edit' },
  { label: t('sheet.protection.delete-entry', '删除'), value: 'delete' }])
const open = ref(false)
const composing = ref(false)
const input = ref('')
const candidate = computed(() => {
  if (composing.value || !input.value.trim()) return {}
  try {
    const users = addProtectionMembers(props.users, input.value, props.userId)
    return users.length > props.users.length ? { users } : { error: t('sheet.protection.no-members-added', '请填写当前用户和已有成员以外的用户 ID。') }
  } catch (reason) { return { error: reason instanceof Error ? reason.message : t('sheet.protection.invalid-member', '用户 ID 无效。') } }
})
function toggle(value: boolean) {
  input.value = ''
  composing.value = false
  open.value = value
  emit('picking', value)
}
function add() {
  if (!open.value || props.disabled || composing.value || !candidate.value.users) return
  emit('update:users', candidate.value.users)
  toggle(false)
}
function changeRole(user: string, value: unknown) {
  if (!props.disabled && !open.value && value === 'delete') emit('update:users', props.users.filter(id => id !== user))
}
watch(() => [props.disabled, props.editState, props.userId] as const, () => { if (open.value) toggle(false) })
</script>

<template>
  <FormItem name="editState" :label="t('sheet.protection.edit-permission', '编辑权限')">
    <RadioGroup v-model:value="edit" class="protection-radio" :options="editOptions" :disabled="disabled"
      :aria-label="sheet ? '工作表编辑权限' : '保护编辑权限'" />
  </FormItem>
  <section v-if="edit === 'designedUserCanEdit'" class="protection-members" :class="{ populated: users.length }" aria-label="指定人员">
    <div class="members-header">
      <span>{{ t('sheet.protection.members', '指定人员') }}</span>
      <Button type="link" size="small" :disabled="disabled" @click="toggle(true)">{{ t('sheet.protection.add-member', '添加人员') }}</Button>
    </div>
    <div class="members-list">
      <div v-for="user in users" :key="user" class="member-row">
        <Tooltip :title="user"><span>{{ user }}</span></Tooltip>
        <Select value="edit" variant="borderless" :aria-label="`${user} 编辑权限`" :disabled="disabled" :options="memberOptions"
          @change="changeRole(user, $event)" />
      </div>
      <p v-if="!users.length" role="status">{{ t('sheet.protection.no-members', '请至少添加一名允许编辑的用户。') }}</p>
    </div>
  </section>
  <FormItem name="viewState" :label="t('sheet.protection.view-permission', '查看权限')">
    <RadioGroup v-model:value="view" class="protection-radio" :options="viewOptions" :disabled="disabled"
      :aria-label="sheet ? '工作表查看权限' : '保护查看权限'" />
  </FormItem>
  <Modal v-if="open" :open="open" :title="t('sheet.protection.add-member', '添加人员')" :closable="false" :keyboard="!composing"
    :ok-button-props="{ disabled: disabled || !candidate.users }" :cancel-button-props="{ disabled: composing }"
    @cancel="!composing && toggle(false)" @ok="add">
    <Form layout="vertical" :model="{ input }" @finish="add">
      <FormItem name="input" :label="t('sheet.protection.allowed-users', '允许编辑的用户 ID')" :validate-status="candidate.error ? 'error' : undefined" :help="candidate.error">
        <Input v-model:value="input" :disabled="disabled" aria-label="允许编辑的用户 ID" :placeholder="t('sheet.protection.users-placeholder', '以逗号或空格分隔')"
          @compositionstart.stop="composing = true" @compositionend.stop="composing = false" />
      </FormItem>
    </Form>
  </Modal>
</template>

<style scoped>
.protection-radio { display: flex; flex-direction: column; gap: 6px; }
.protection-members { display: flex; flex-direction: column; height: 176px; box-sizing: border-box; padding: 12px; border: 1px solid v-bind('token.colorBorder'); border-radius: 6px; }
.protection-members.populated { height: 270px; }
.members-header, .member-row { display: flex; align-items: center; justify-content: space-between; gap: 6px; }
.members-header { padding-bottom: 8px; border-bottom: 1px solid v-bind('token.colorSplit'); }
.members-list { min-height: 0; overflow-y: auto; margin-top: 8px; }
.members-list p { font-size: 12px; color: v-bind('token.colorTextSecondary'); }
.member-row > span { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.member-row :deep(.ant-select) { width: 90px; flex-shrink: 0; }
</style>
