<script setup lang="ts">
import { Alert, Button, CheckboxGroup, Empty, Flex, Form, FormItem, Input, InputNumber, Listy, Modal, Select, Space, Tag } from 'antdv-next'
import { computed, ref, watch } from 'vue'
import {
  OFFICE_SERVER_ACTIONS, type OfficeServerAction, type OfficeServerGrant, type OfficeServerPolicy,
} from '../office-server-protocol'
import { compileOfficePermissionRule, officePermissionRuleDraft } from '../office-permission-rule'
import type { OfficeDirectoryMember } from '../office-external-access'

const props = defineProps<{
  policy: OfficeServerPolicy
  sheets: readonly { id: string; name: string }[]
  members?: readonly OfficeDirectoryMember[]
  replace: (unitId: string, generation: number, grants: OfficeServerGrant[]) => Promise<void>
}>()

const actions: Record<OfficeServerAction, string> = {
  view: '查看', edit: '编辑', copy: '复制', comment: '评论', chat: '聊天', export: '导出', print: '打印', manage: '管理权限', restore: '恢复版本',
}
const actionOptions = OFFICE_SERVER_ACTIONS.map(value => ({ value, label: actions[value] }))
const sheetOptions = computed(() => props.sheets.map(sheet => ({ value: sheet.id, label: sheet.name })))
const memberOptions = computed(() => props.members?.map(member => ({ value: member.userId, label: member.displayName + ' · ' + member.userId })) ?? [])
const scopeOptions = computed(() => [
  { value: 'unit', label: '当前文档' },
  ...(props.sheets.length ? [{ value: 'sheet', label: '工作表' }, { value: 'range', label: '单元格范围' }] : []),
  { value: 'entity', label: '对象' }, { value: 'path', label: '模型路径' },
])
const capabilities = computed(() => OFFICE_SERVER_ACTIONS.filter(action => props.policy.capabilities[action]))
const query = ref('')
const visible = computed(() => {
  const term = query.value.trim().toLocaleLowerCase()
  return props.policy.grants.filter(grant => !term || (grant.userId + ' ' + scopeLabel(grant)).toLocaleLowerCase().includes(term))
})
const owner = ref<{ unitId: string; generation: number; grant?: OfficeServerGrant; remove: boolean }>()
const draft = ref(officePermissionRuleDraft())
const effect = computed({
  get: () => draft.value.deny ? 'deny' : 'allow',
  set: (value: string) => { draft.value.deny = value === 'deny' },
})
const busy = ref(false)
const error = ref('')
const stale = computed(() => owner.value !== undefined && (owner.value.unitId !== props.policy.unitId
  || owner.value.generation !== props.policy.generation || !props.policy.canManage))

watch(() => [props.policy.unitId, props.policy.canManage] as const, ([unitId, canManage]) => {
  if (unitId !== owner.value?.unitId || !canManage) close()
})

function scopeLabel(grant: OfficeServerGrant): string {
  const { scope } = grant
  if (scope.kind === 'unit') return '当前文档'
  if (scope.kind === 'entity') return '对象 ' + scope.id
  if (scope.kind === 'path') return scope.path.map(segment => segment.value).join(' / ')
  const name = props.sheets.find(sheet => sheet.id === scope.sheetId)?.name ?? scope.sheetId
  if (scope.kind === 'sheet') return name
  return `${name} · R${scope.startRow + 1}C${scope.startColumn + 1}:R${scope.endRow + 1}C${scope.endColumn + 1}`
}

function edit(grant?: OfficeServerGrant, remove = false): void {
  if (!props.policy.canManage || busy.value) return
  owner.value = { unitId: props.policy.unitId, generation: props.policy.generation, grant, remove }
  draft.value = officePermissionRuleDraft(grant)
  error.value = ''
}

function close(): void {
  owner.value = undefined
  error.value = ''
  busy.value = false
}

async function save(): Promise<void> {
  const opened = owner.value
  if (!opened || stale.value || busy.value) return
  try {
    const grantId = opened.grant?.grantId ?? crypto.randomUUID()
    const remaining = props.policy.grants.filter(rule => rule.grantId !== grantId)
    if (!opened.remove) remaining.push(compileOfficePermissionRule(draft.value, grantId, new Set(props.sheets.map(sheet => sheet.id))))
    busy.value = true
    error.value = ''
    await props.replace(opened.unitId, opened.generation, remaining)
    if (owner.value === opened) close()
  } catch (reason) {
    if (owner.value === opened) error.value = reason instanceof Error ? reason.message : '保存共享权限失败。'
  } finally {
    if (owner.value === opened) busy.value = false
  }
}

function cancel(): void {
  if (!busy.value) close()
}
</script>

<template>
  <Space direction="vertical" :size="8" style="width: 100%">
    <Space wrap aria-label="当前用户的文档级权限">
      <Tag v-for="action in capabilities" :key="action">{{ actions[action] }}</Tag>
    </Space>
    <Flex align="end" justify="space-between" :gap="8" wrap>
      <Form layout="vertical"><FormItem label="筛选共享规则"><Input v-model:value="query" placeholder="用户或目标" allow-clear /></FormItem></Form>
      <Button v-if="policy.canManage" size="small" @click="edit()">添加规则</Button>
    </Flex>
    <Listy v-if="visible.length" :items="visible" row-key="grantId" :row-hoverable="false">
      <template #itemRender="grant">
        <Flex align="start" justify="space-between" :gap="8" wrap>
          <Space direction="vertical" :size="3">
            <span>{{ grant.userId === '*' ? '所有用户' : grant.userId }} · {{ scopeLabel(grant) }}</span>
            <Space wrap><Tag :color="grant.deny ? 'error' : 'success'">{{ grant.deny ? '拒绝' : '允许' }}</Tag>{{ grant.actions.map((action: OfficeServerAction) => actions[action]).join('、') }}</Space>
          </Space>
          <Space v-if="policy.canManage">
            <Button size="small" @click="edit(grant)">编辑</Button>
            <Button size="small" danger @click="edit(grant, true)">删除</Button>
          </Space>
        </Flex>
      </template>
    </Listy>
    <Empty v-else :image="Empty.PRESENTED_IMAGE_SIMPLE" description="没有匹配的共享规则" />
  </Space>
  <Modal :open="!!owner" :title="owner?.remove ? '删除共享规则' : owner?.grant ? '编辑共享规则' : '添加共享规则'"
    :confirm-loading="busy" :ok-button-props="{ disabled: stale, danger: owner?.remove }" :mask-closable="false" :keyboard="!busy"
    @ok="save" @cancel="cancel">
    <Alert v-if="stale || error" type="error" show-icon :message="stale ? '共享权限已经更新，请重新打开规则。' : error" />
    <p v-if="owner?.remove && owner.grant">删除 {{ owner.grant.userId }} 在 {{ scopeLabel(owner.grant) }} 的这条共享规则？</p>
    <Form v-else :model="draft" :disabled="busy || stale" layout="vertical" @finish="save">
      <FormItem v-if="memberOptions.length" label="从文档成员选择"><Select :value="draft.userId" :options="memberOptions" show-search option-filter-prop="label" @update:value="value => { if (typeof value === 'string') draft.userId = value }" /></FormItem>
      <FormItem label="用户标识" name="userId" required><Input v-model:value="draft.userId" placeholder="账户 ID，* 表示所有用户" :maxlength="256" /></FormItem>
      <FormItem label="作用范围" name="kind"><Select v-model:value="draft.kind" :options="scopeOptions" /></FormItem>
      <FormItem v-if="draft.kind === 'sheet' || draft.kind === 'range'" label="工作表" name="sheetId" required>
        <Select v-model:value="draft.sheetId" :options="sheetOptions" />
      </FormItem>
      <template v-if="draft.kind === 'range'">
        <Flex :gap="12" wrap>
          <FormItem label="起始行" name="startRow"><InputNumber v-model:value="draft.startRow" :min="1" :max="1048576" /></FormItem>
          <FormItem label="结束行" name="endRow"><InputNumber v-model:value="draft.endRow" :min="1" :max="1048576" /></FormItem>
          <FormItem label="起始列" name="startColumn"><InputNumber v-model:value="draft.startColumn" :min="1" :max="16384" /></FormItem>
          <FormItem label="结束列" name="endColumn"><InputNumber v-model:value="draft.endColumn" :min="1" :max="16384" /></FormItem>
        </Flex>
      </template>
      <FormItem v-if="draft.kind === 'entity'" label="对象标识" name="entityId" required><Input v-model:value="draft.entityId" :maxlength="256" /></FormItem>
      <FormItem v-if="draft.kind === 'path'" label="模型路径" name="path" required extra="使用带 kind 和 value 的 JSON 路径段。"><Input.TextArea v-model:value="draft.path" :rows="4" /></FormItem>
      <FormItem label="操作" name="actions" required><CheckboxGroup v-model:value="draft.actions" :options="actionOptions" /></FormItem>
      <FormItem label="规则效果" name="deny"><Select v-model:value="effect" :options="[{ value: 'allow', label: '允许' }, { value: 'deny', label: '拒绝' }]" /></FormItem>
    </Form>
  </Modal>
</template>
