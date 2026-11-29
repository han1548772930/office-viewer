<script setup lang="ts">
import { Alert, Button, Checkbox, Divider, Drawer, Empty, Form, FormItem, Input, List, ListItem, Modal, Progress, Select, Space, Tag, theme } from 'antdv-next'
import { computed, onBeforeUnmount, reactive, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../../api/office-studio'
import { OfficeServerPlugin } from '../office-server-plugin'
import type { OfficeJobKind, OfficeServerComment, OfficeServerJob, SyncVersion } from '../office-server-protocol'

const props = defineProps<{ open: boolean; studio: OfficeStudio; unitId: string }>()
const emit = defineEmits<{ 'update:open': [value: boolean] }>()
const { token } = theme.useToken()
const form = reactive({ baseUrl: 'http://127.0.0.1:8790', token: '', mode: 'create', remoteUnitId: '', resetHistory: false })
const plugin = shallowRef<OfficeServerPlugin>()
const busy = ref(false), error = ref(''), comment = ref(''), comparisonRevision = ref<number>()
const restoreTarget = shallowRef<{ unitId: string; revision: number }>()
const conflictChoice = ref<'remote' | 'local'>()
const state = computed(() => plugin.value?.state.connections[props.unitId])
const policy = computed(() => plugin.value?.state.policies[props.unitId])
const versions = computed(() => plugin.value?.state.versions[props.unitId] ?? [])
const jobs = computed(() => plugin.value?.state.jobs[props.unitId] ?? [])
const comments = computed(() => (plugin.value?.state.comments[props.unitId] ?? []).filter(item => !item.deleted))
const statusLabel = computed(() => ({ connecting: '正在连接', ready: '已同步', syncing: '正在同步', offline: '离线，编辑已保留', conflict: '存在冲突', error: '同步失败', closed: '已断开' })[state.value?.status ?? 'closed'])
const canWriteComment = computed(() => policy.value?.capabilities.comment === true)
const jobLabels = { queued: '排队中', running: '执行中', succeeded: '已完成', failed: '失败', cancelled: '已取消' }
let disposed = false, refreshTimer: ReturnType<typeof setTimeout> | undefined
function message(reason: unknown): string { return reason instanceof Error ? reason.message : '服务请求失败。' }
async function run(action: () => Promise<void>): Promise<void> {
  if (busy.value || disposed) return
  busy.value = true; error.value = ''
  try { await action() } catch (reason) { if (!disposed) error.value = message(reason) }
  finally { if (!disposed) busy.value = false }
}
async function refresh(): Promise<void> {
  const current = plugin.value, unitId = props.unitId
  if (!current?.session(unitId)) return
  await current.refresh(unitId)
  scheduleRefresh()
}
function scheduleRefresh(): void {
  clearTimeout(refreshTimer)
  if (!disposed && props.open && jobs.value.some(job => job.status === 'queued' || job.status === 'running')) refreshTimer = setTimeout(() => { void refresh().catch(reason => { error.value = message(reason) }) }, 3000)
}
async function connect(): Promise<void> {
  const unitId = form.mode === 'open' ? form.remoteUnitId.trim() : props.unitId
  if (!unitId) throw new Error('请输入共享文档标识。')
  let current = plugin.value
  if (!current) {
    const bearer = form.token
    current = new OfficeServerPlugin(props.studio, { baseUrl: form.baseUrl, token: () => bearer,
      onEvents: id => { if (props.open && id === props.unitId) { clearTimeout(refreshTimer); refreshTimer = setTimeout(() => { void refresh().catch(reason => { error.value = message(reason) }) }, 250) } },
    })
    plugin.value = current
  }
  try {
    if (form.mode === 'open') await current.open(unitId, { resetLocalHistory: form.resetHistory })
    else await current.connect(unitId, { create: form.mode === 'create', keepLocal: form.mode === 'merge', resetLocalHistory: form.resetHistory })
    form.token = ''; await current.refresh(unitId)
  } catch (reason) {
    if (!current.session(unitId) && !Object.keys(current.state.connections).some(id => current?.session(id))) { current.dispose(); plugin.value = undefined }
    throw reason
  }
}
function disconnect(): void { clearTimeout(refreshTimer); plugin.value?.disconnect(props.unitId) }
function disconnectAll(): void { clearTimeout(refreshTimer); plugin.value?.dispose(); plugin.value = undefined; form.token = '' }
async function createJob(kind: OfficeJobKind): Promise<void> {
  const current = plugin.value, unitId = props.unitId
  if (!current) return
  await current.flush(unitId)
  const session = current.session(unitId)
  if (!session) return
  await current.client.createJob(unitId, session.state.serverRevision, kind)
  await refresh()
}
async function cancelJob(job: OfficeServerJob): Promise<void> {
  const current = plugin.value; if (!current) return
  await current.client.cancelJob(job.unitId, job.jobId); await refresh()
}
async function downloadResult(job: OfficeServerJob): Promise<void> {
  const current = plugin.value; if (!current) return
  const value = await current.client.jobResult(job.unitId, job.jobId), url = URL.createObjectURL(new Blob([JSON.stringify(value, null, 2)], { type: 'application/json' }))
  try {
    const link = document.createElement('a'); link.href = url; link.download = `office-${job.kind.kind}-${job.sourceRevision}.json`; link.click()
  } finally { setTimeout(() => URL.revokeObjectURL(url), 1000) }
}
async function postComment(): Promise<void> {
  const current = plugin.value, unitId = props.unitId, body = comment.value.trim()
  if (!current || !body) return
  await current.flush(unitId)
  const session = current.session(unitId); if (!session) return
  await current.client.writeComment(unitId, { commentId: crypto.randomUUID(), body, sourceRevision: session.state.serverRevision })
  if (props.unitId === unitId) comment.value = ''
  await refresh()
}
async function resolveComment(item: OfficeServerComment): Promise<void> {
  const current = plugin.value; if (!current) return
  const session = current.session(item.unitId); if (!session) return
  await current.client.writeComment(item.unitId, { commentId: item.commentId, resolved: !item.resolved, sourceRevision: session.state.serverRevision, expectedUpdatedAt: item.updatedAt })
  await refresh()
}
async function restore(): Promise<void> {
  const target = restoreTarget.value, current = plugin.value
  if (!target || !current || target.unitId !== props.unitId) return
  await current.restore(target.unitId, target.revision); restoreTarget.value = undefined
}
async function resolveConflict(): Promise<void> {
  const session = plugin.value?.session(props.unitId), choice = conflictChoice.value
  if (!session || !choice) return
  await session.resolveConflict(choice); conflictChoice.value = undefined; await refresh()
}
function downloadRecovery(): void {
  const session = plugin.value?.session(props.unitId); if (!session) return
  const url = URL.createObjectURL(new Blob([JSON.stringify(session.recoverySnapshot(), null, 2)], { type: 'application/json' }))
  try { const link = document.createElement('a'); link.href = url; link.download = 'office-sync-recovery.json'; link.click() }
  finally { setTimeout(() => URL.revokeObjectURL(url), 1000) }
}
function revisionLabel(version: SyncVersion): string { return `版本 ${version.revision} · ${new Date(version.timestamp).toLocaleString()}${version.label ? ' · ' + version.label : ''}` }
watch(() => [props.open, props.unitId] as const, () => {
  restoreTarget.value = undefined; conflictChoice.value = undefined; comparisonRevision.value = undefined; comment.value = ''; clearTimeout(refreshTimer)
  if (props.open && plugin.value?.session(props.unitId)) void run(refresh)
})
onBeforeUnmount(() => { disposed = true; disconnectAll() })
</script>

<template>
  <Drawer :open="open" title="协作与版本" :width="460" :styles="{ body: { padding: token.paddingLG + 'px' } }" @update:open="emit('update:open', $event)">
    <Alert v-if="error" type="error" :message="error" show-icon closable @close="error = ''" />
    <p><Tag :color="state?.status === 'ready' ? 'success' : state?.status === 'conflict' || state?.status === 'error' ? 'error' : 'default'">{{ statusLabel }}</Tag></p>
    <Form v-if="!state || state.status === 'closed'" :model="form" layout="vertical" @finish="run(connect)">
      <FormItem label="服务地址" name="baseUrl" required><Input v-model:value="form.baseUrl" :disabled="busy || !!plugin" autocomplete="url" /></FormItem>
      <FormItem v-if="!plugin" label="访问凭据" name="token" required><Input.Password v-model:value="form.token" :disabled="busy" autocomplete="off" /></FormItem>
      <FormItem label="连接方式" name="mode"><Select v-model:value="form.mode" :disabled="busy" :options="[{ value: 'create', label: '将当前文档保存到服务' }, { value: 'merge', label: '接入已存文档，保留本地编辑' }, { value: 'open', label: '打开共享文档' }]" /></FormItem>
      <FormItem v-if="form.mode === 'open'" label="共享文档标识" name="remoteUnitId" required><Input v-model:value="form.remoteUnitId" :disabled="busy" :maxlength="256" /></FormItem>
      <FormItem name="resetHistory"><Checkbox v-model:checked="form.resetHistory" :disabled="busy">接入时重置现有撤销历史，保留文档内容</Checkbox></FormItem>
      <p :style="{ color: token.colorTextSecondary }">登录身份须与当前工作台用户 {{ studio.currentUserId }} 一致。</p>
      <Button type="primary" html-type="submit" :loading="busy">连接当前文档</Button>
    </Form>
    <template v-else>
      <Form layout="vertical"><FormItem label="共享文档标识"><Input :value="unitId" readonly /></FormItem></Form>
      <p role="status">已确认版本 {{ state.serverRevision }} · 待确认 {{ state.pendingCount }} 项 · {{ state.durable ? '本地日志已保存' : '正在保存本地日志' }}</p>
      <Space wrap>
        <Button :disabled="busy" @click="run(() => plugin!.flush(unitId))">立即同步</Button>
        <Button v-if="state.status === 'offline' || state.status === 'error'" :disabled="busy" @click="run(() => plugin!.session(unitId)!.retry())">重试连接</Button>
        <Button :disabled="busy" @click="run(refresh)">刷新</Button>
        <Button :disabled="busy" @click="disconnect">断开当前文档</Button>
      </Space>
      <Space v-if="state.status === 'conflict' || state.status === 'error'" wrap :style="{ marginBlockStart: token.marginSM + 'px' }">
        <Button :disabled="busy" @click="downloadRecovery">保存本地恢复副本</Button>
        <Button :disabled="busy" @click="conflictChoice = 'remote'">采用服务版本</Button>
        <Button :disabled="busy || !policy?.capabilities.edit" @click="conflictChoice = 'local'">以当前内容合并</Button>
      </Space>
      <Divider title-placement="start">历史版本</Divider>
      <List size="small" :data-source="versions">
        <template #renderItem="{ item }"><ListItem><span>{{ revisionLabel(item) }}</span><template #actions><Button size="small" :disabled="busy || !policy?.capabilities.restore || item.revision === state.serverRevision" @click="restoreTarget = { unitId, revision: item.revision }">恢复</Button></template></ListItem></template>
      </List>
      <Empty v-if="!versions.length" description="暂无历史版本" :image="Empty.PRESENTED_IMAGE_SIMPLE" />
      <Divider title-placement="start">同步作业</Divider>
      <Space wrap>
        <Button :disabled="busy || !policy?.capabilities.export" @click="run(() => createJob({ kind: 'snapshot' }))">保存版本快照</Button>
        <Button :disabled="busy || !policy?.capabilities.export" @click="run(() => createJob({ kind: 'mediaManifest' }))">生成媒体清单</Button>
      </Space>
      <Form :model="{ comparisonRevision }" layout="vertical" @finish="comparisonRevision !== undefined && run(() => createJob({ kind: 'revisionDiff', fromRevision: comparisonRevision! }))">
        <FormItem label="与历史版本比较" name="comparisonRevision"><Select v-model:value="comparisonRevision" :disabled="busy" :options="versions.map(item => ({ value: item.revision, label: '版本 ' + item.revision }))" /></FormItem>
        <Button html-type="submit" :disabled="busy || comparisonRevision === undefined || !policy?.capabilities.export">生成版本差异</Button>
      </Form>
      <List size="small" :data-source="jobs">
        <template #renderItem="{ item }"><ListItem><div><span>{{ item.kind.kind === 'snapshot' ? '版本快照' : item.kind.kind === 'revisionDiff' ? '版本差异' : '媒体清单' }} · {{ jobLabels[item.status] }}</span><Progress v-if="item.total" :percent="Math.min(100, Math.round(item.completed / item.total * 100))" size="small" /><p v-if="item.error">{{ item.error.message }}</p></div><template #actions><Button v-if="item.status === 'queued' || item.status === 'running'" size="small" :disabled="busy" @click="run(() => cancelJob(item))">取消</Button><Button v-if="item.status === 'succeeded'" size="small" :disabled="busy" @click="run(() => downloadResult(item))">下载结果</Button></template></ListItem></template>
      </List>
      <Divider title-placement="start">文档评论</Divider>
      <List size="small" :data-source="comments">
        <template #renderItem="{ item }"><ListItem><div><p>{{ item.body }}</p><span :style="{ color: token.colorTextSecondary }">{{ item.userId }} · {{ item.resolved ? '已解决' : '未解决' }}</span></div><template #actions><Button size="small" :disabled="busy || !canWriteComment" @click="run(() => resolveComment(item))">{{ item.resolved ? '重新打开' : '解决' }}</Button></template></ListItem></template>
      </List>
      <Form :model="{ comment }" layout="vertical" @finish="run(postComment)"><FormItem label="添加文档评论" name="comment"><Input.TextArea v-model:value="comment" :disabled="busy || !canWriteComment" :maxlength="100000" :auto-size="{ minRows: 2, maxRows: 6 }" /></FormItem><Button html-type="submit" :disabled="busy || !canWriteComment || !comment.trim()">发送评论</Button></Form>
    </template>
    <Divider v-if="plugin" /><Button v-if="plugin" :disabled="busy" @click="disconnectAll">退出服务连接</Button>
    <Modal :open="!!restoreTarget" title="恢复历史版本" ok-text="恢复" cancel-text="取消" :confirm-loading="busy" @ok="run(restore)" @cancel="restoreTarget = undefined"><p>将版本 {{ restoreTarget?.revision }} 的内容保存为新版本，现有版本记录会保留。</p></Modal>
    <Modal :open="!!conflictChoice" title="处理同步冲突" ok-text="应用" cancel-text="取消" :confirm-loading="busy" @ok="run(resolveConflict)" @cancel="conflictChoice = undefined"><p>{{ conflictChoice === 'remote' ? '采用当前服务端版本。本地内容和未确认事务会先保存在离线恢复记录中。' : '以当前工作台内容生成新的合并事务，服务端版本记录会保留。本地内容和原事务会先保存为恢复记录。' }}</p></Modal>
  </Drawer>
</template>
