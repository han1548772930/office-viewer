<script setup lang="ts">
import { Alert, Button, Empty, Form, FormItem, Input, InputNumber, Listy, Pagination, Popconfirm, Select, Space, Tag, theme } from 'antdv-next'
import { computed, onBeforeUnmount, reactive, ref, shallowRef, watch } from 'vue'
import type { OfficeServerPlugin } from '../office-server-plugin'
import { createExternalAccessRequest, OFFICE_EXTERNAL_ACTIONS, type OfficeExternalAccess, type OfficeExternalAccessCreate, type OfficeExternalAction } from '../office-external-access'
import { OFFICE_EXTERNAL_ACCESS_COMMANDS, type OfficeExternalAccessCommandInput } from '../../../api/office-external-access-commands'

const props = defineProps<{ plugin: OfficeServerPlugin; unitId: string; locale: string }>()
const { token } = theme.useToken()
const state = computed(() => props.plugin.state.directories[props.unitId])
const identity = computed(() => props.plugin.state.identities[props.unitId])
const canManage = computed(() => props.plugin.policy(props.unitId)?.capabilities.manage === true)
const form = reactive({ name: '', days: 7, actions: ['view', 'edit', 'copy', 'comment', 'chat', 'export', 'print'] as OfficeExternalAction[] })
const edit = shallowRef<OfficeExternalAccess>(), pending = shallowRef<OfficeExternalAccessCreate>()
const credential = ref(''), guestName = ref(''), error = ref(''), busy = ref(false), page = ref(1)
const labels = { view: '查看', edit: '编辑', copy: '复制', comment: '评论', chat: '聊天', export: '导出', print: '打印' }
const actionLabels = (actions: readonly OfficeExternalAction[]) => actions.map(action => labels[action]).join('、')
const rights = OFFICE_EXTERNAL_ACTIONS.map(value => ({ value, label: labels[value], disabled: value === 'view' }))
const clock = computed(() => new Intl.DateTimeFormat(props.locale, { dateStyle: 'short', timeStyle: 'short' }))
const visible = computed(() => state.value?.access.slice((page.value - 1) * 10, page.value * 10) ?? [])
let generation = 0, disposed = false
function command<R>(action: keyof typeof OFFICE_EXTERNAL_ACCESS_COMMANDS, extra: Omit<OfficeExternalAccessCommandInput, 'unitId'> = {}): Promise<R | false> {
  return props.plugin.studio.executeCommand<OfficeExternalAccessCommandInput, R | false>(OFFICE_EXTERNAL_ACCESS_COMMANDS[action], { unitId: props.unitId, ...extra })
}
async function run(action: (current: () => boolean) => Promise<void>): Promise<void> {
  if (busy.value || disposed) return
  const owner = generation
  const current = () => !disposed && owner === generation
  busy.value = true; error.value = ''
  try { await action(current) } catch (reason) { if (current()) error.value = reason instanceof Error ? reason.message : '外部访问操作失败。' }
  finally { if (current()) busy.value = false }
}
async function save(current: () => boolean): Promise<void> {
  if (!canManage.value) return
  if (!Number.isInteger(form.days) || form.days < 1 || form.days > 90) throw new Error('有效天数必须为 1 至 90 天。')
  const expiresAt = Date.now() + form.days * 86_400_000
  if (edit.value) {
    const result = await command<OfficeExternalAccess>('update', { accessId: edit.value.accessId,
      update: { expectedGeneration: edit.value.generation, actions: [...form.actions], expiresAt, revoked: false } })
    if (result === false || !current()) return
    edit.value = undefined
  } else {
    pending.value ??= createExternalAccessRequest(form.name, form.actions, expiresAt)
    const input = pending.value, result = await command<OfficeExternalAccess>('create', { create: input })
    if (result === false || !current()) return
    credential.value = input.token; pending.value = undefined
  }
  await command('list')
}
function startEdit(value: OfficeExternalAccess): void {
  if (busy.value || pending.value) return
  edit.value = value; form.name = value.displayName; form.actions = [...value.actions]
  form.days = Math.max(1, Math.min(90, Math.ceil((value.expiresAt - Date.now()) / 86_400_000)))
}
async function revoke(value: OfficeExternalAccess): Promise<void> {
  await command('update', { accessId: value.accessId, update: { expectedGeneration: value.generation, actions: value.actions, expiresAt: value.expiresAt, revoked: true } })
  await command('list')
}
watch(() => [props.plugin, props.unitId, canManage.value] as const, () => {
  generation++; busy.value = false; credential.value = ''; pending.value = undefined; edit.value = undefined; error.value = ''; page.value = 1
  if (canManage.value) void run(async () => { await command('list') })
}, { immediate: true })
watch(identity, value => { guestName.value = value?.displayName ?? '' }, { immediate: true })
watch(() => state.value?.access.length ?? 0, length => { page.value = Math.min(page.value, Math.max(1, Math.ceil(length / 10))) })
onBeforeUnmount(() => { disposed = true; generation++; credential.value = ''; pending.value = undefined })
</script>

<template>
  <section aria-label="外部用户访问">
    <Alert v-if="error" type="error" :message="error" show-icon closable @close="error = ''" />
    <Form v-if="identity?.externalAccess" layout="vertical" @finish="run(async () => { await command('rename', { displayName: guestName }) })">
      <FormItem label="我的显示名称" required><Input v-model:value="guestName" :maxlength="127" :disabled="busy" /></FormItem>
      <Button html-type="submit" :loading="busy">修改显示名称</Button>
      <p :style="{ color: token.colorTextSecondary }">访问到期：{{ clock.format(identity.externalAccess.expiresAt) }}</p>
    </Form>
    <template v-if="canManage">
      <Form :model="form" layout="vertical" @finish="run(save)">
        <FormItem :label="edit ? '外部用户' : '邀请显示名称'" name="name" required><Input v-model:value="form.name" :maxlength="127" :disabled="busy || !!pending || !!edit" /></FormItem>
        <FormItem label="允许操作" name="actions" required><Select v-model:value="form.actions" mode="multiple" :options="rights" :disabled="busy || !!pending" /></FormItem>
        <FormItem label="从保存起有效天数" name="days" required><InputNumber v-model:value="form.days" :min="1" :max="90" :precision="0" :disabled="busy || !!pending" /></FormItem>
        <Space wrap>
          <Button type="primary" html-type="submit" :loading="busy">{{ pending ? '重试创建邀请' : edit ? '保存访问设置' : '创建邀请凭据' }}</Button>
          <Button v-if="edit" :disabled="busy" @click="edit = undefined">取消修改</Button>
          <Button v-if="pending" :disabled="busy" @click="pending = undefined">放弃重试</Button>
        </Space>
      </Form>
      <Form v-if="credential" layout="vertical" :style="{ marginBlockStart: token.margin + 'px' }">
        <FormItem label="邀请凭据"><Input.TextArea :value="credential" readonly :auto-size="{ minRows: 2, maxRows: 4 }" /></FormItem>
        <p>将服务地址和此凭据交给受邀者，对方选择“接受外部访问”即可打开文档。</p>
        <Button @click="credential = ''">隐藏凭据</Button>
      </Form>
      <Space wrap :style="{ marginBlock: token.margin + 'px' }">
        <Button :loading="busy" @click="run(async () => { await command('list') })">刷新访问列表</Button>
        <Button v-if="state?.hasMoreAccess" :disabled="busy" @click="run(async () => { await command('list', { append: true }) })">加载更多</Button>
      </Space>
      <Listy v-if="visible.length" :items="visible" row-key="accessId" :row-hoverable="false">
        <template #itemRender="access">
          <div>
            <Space wrap><span>{{ access.displayName }}</span><Tag>{{ access.revoked ? '已撤销' : access.expiresAt <= Date.now() ? '已到期' : access.acceptedAt ? '已接受' : '待接受' }}</Tag></Space>
            <p :style="{ color: token.colorTextSecondary }">{{ actionLabels(access.actions) }} · {{ clock.format(access.expiresAt) }}</p>
            <Space v-if="!access.revoked">
              <Button size="small" :disabled="busy || !!pending" @click="startEdit(access)">修改权限或延期</Button>
              <Popconfirm title="撤销此凭据的访问权限？" @confirm="run(async () => { await revoke(access) })"><Button size="small" danger :disabled="busy">撤销访问</Button></Popconfirm>
            </Space>
          </div>
        </template>
      </Listy>
      <Empty v-else-if="state?.accessLoaded" description="暂无外部访问" :image="Empty.PRESENTED_IMAGE_SIMPLE" />
      <Pagination v-if="(state?.access.length ?? 0) > 10" v-model:current="page" :total="state?.access.length" :page-size="10" :show-size-changer="false" />
    </template>
  </section>
</template>
