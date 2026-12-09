<script setup lang="ts">
import { Alert, Avatar, Button, Checkbox, Divider, Drawer, Empty, Flex, Form, FormItem, Input, Listy, Modal, Pagination, Progress, Select, Space, Tag, theme, type ListyProps } from 'antdv-next'
import { computed, onBeforeUnmount, reactive, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../../api/office-studio'
import type { FPdf } from '../../../api/pdf-facade.ts'
import { hasPdfUnitId } from '../../../api/pdf-facade.ts'
import { pdfServerUnitsFor } from '../../../api/pdf-server-facade.ts'
import { OfficeServerPlugin } from '../office-server-plugin'
import type { OfficeJobKind, OfficeServerGrant, OfficeServerJob, SyncValue, SyncVersion } from '../office-server-protocol'
import type { SyncUnitSession } from '../sync-unit-session'
import OfficeHistoryViewer from '../../history/views/OfficeHistoryViewer.vue'
import { officePresenceColor } from '../office-presence-style'
import type { OfficePresenceMember } from '../office-presence-value'
import OfficeServerPermissions from './OfficeServerPermissions.vue'
import OfficeServerEmbeddings from './OfficeServerEmbeddings.vue'
import OfficeServerThreads from './OfficeServerThreads.vue'
import OfficeServerChat from './OfficeServerChat.vue'
import OfficeServerExternalAccess from './OfficeServerExternalAccess.vue'
import OfficeServerMembers from './OfficeServerMembers.vue'

const props = defineProps<{ open: boolean; studio: OfficeStudio; unitId: string; requestedUnitId?: string; requestedUnitType?: 1 | 2 | 'pdf'; pdf?: boolean }>()
const emit = defineEmits<{ 'update:open': [value: boolean]; connection: [plugin: OfficeServerPlugin | undefined]; pdfOpened: [pdf: FPdf] }>()
const { token } = theme.useToken()
const form = reactive({ baseUrl: 'http://127.0.0.1:8790', token: '', mode: 'create', remoteUnitId: '', displayName: '', resetHistory: false })
try { form.baseUrl = localStorage.getItem('officeStudio.serviceEndpoint') || form.baseUrl } catch { /* Storage is optional. */ }
const plugin = shallowRef<OfficeServerPlugin>()
const busy = ref(false), error = ref(''), comparisonRevision = ref<number>()
const restoreTarget = shallowRef<{ plugin: OfficeServerPlugin; owner: SyncUnitSession; unitId: string; revision: number }>()
const historyTarget = shallowRef<{ plugin: OfficeServerPlugin; owner: SyncUnitSession; unitId: string; sourceRevision: number; fromRevision?: number; jobId?: string }>()
const versionPage = ref(1)
const embeddingGeneration = ref(0)
const conflictChoice = ref<'remote' | 'local'>()
const linkCopied = ref(false)
const pdfMode = computed(() => props.pdf || props.requestedUnitType === 'pdf' || hasPdfUnitId(props.studio, props.unitId))
const pdfServer = computed(() => pdfServerUnitsFor(props.studio))
const boundPdfs = new Set<string>()
const pdfBinding = computed(() => pdfMode.value ? pdfServer.value.binding(props.unitId) : undefined)
const state = computed(() => pdfMode.value ? pdfBinding.value?.state : plugin.value?.state.connections[props.unitId])
const policy = computed(() => pdfMode.value ? pdfBinding.value?.policy : plugin.value?.state.policies[props.unitId])
const modeOptions = computed(() => [
  { value: 'create', label: '将当前文档保存到服务', disabled: pdfMode.value && !props.unitId },
  ...(!pdfMode.value ? [{ value: 'merge', label: '接入已存文档，保留本地编辑' }] : []),
  { value: 'open', label: '打开共享文档' },
  { value: 'external', label: '接受外部访问', disabled: !!plugin.value },
])
const conflictMembers = computed(() => {
  if (!conflictChoice.value || !state.value) return []
  return (plugin.value?.session(props.unitId)?.linkedUnitIds() ?? []).map(id => {
    if (!plugin.value?.policy(id)?.capabilities.view) return id
    return props.studio.getWorkbookModel(id)?.name ?? props.studio.getDocumentModel(id)?.name ?? id
  })
})
const permissionSheets = computed(() => props.studio.getWorkbookModel(props.unitId)?.sheets.map(({ id, name }) => ({ id, name })) ?? [])
const versions = computed(() => plugin.value?.state.versions[props.unitId] ?? [])
const visibleVersions = computed(() => versions.value.slice((versionPage.value - 1) * 10, versionPage.value * 10))
const versionDay = computed(() => new Intl.DateTimeFormat(props.studio.regionalSettings.locale.value, { dateStyle: 'long' }))
const versionTime = computed(() => new Intl.DateTimeFormat(props.studio.regionalSettings.locale.value, { timeStyle: 'short' }))
const versionGroup: ListyProps['group'] = { key: (version: SyncVersion) => versionDay.value.format(version.timestamp), title: day => String(day) }
const historyHasMore = computed(() => plugin.value?.state.historyHasMore[props.unitId] ?? false)
const historyLoading = computed(() => plugin.value?.state.historyLoading[props.unitId] ?? false)
const jobs = computed(() => plugin.value?.state.jobs[props.unitId] ?? [])
const comments = computed(() => plugin.value?.state.comments[props.unitId] ?? [])
const members = computed(() => plugin.value?.state.presence[props.unitId] ?? [])
const presenceKey = (member: OfficePresenceMember) => JSON.stringify([member.userId, member.clientId])
const statusLabel = computed(() => ({ connecting: '正在连接', ready: '已同步', syncing: '正在同步', offline: '离线，编辑已保留', conflict: '存在冲突', error: '同步失败', closed: '已断开' })[state.value?.status ?? 'closed'])
const canWriteComment = computed(() => policy.value?.capabilities.comment === true)
const jobLabels = { queued: '排队中', running: '执行中', succeeded: '已完成', failed: '失败', cancelled: '已取消' }
function jobStatusLabel(status: unknown): string { return typeof status === 'string' && Object.hasOwn(jobLabels, status) ? jobLabels[status as keyof typeof jobLabels] : '' }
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
function eventType(entry: SyncValue): string | undefined {
  if (!entry || typeof entry !== 'object' || Array.isArray(entry)) return undefined
  const event = entry.event
  return event && typeof event === 'object' && !Array.isArray(event) && typeof event.type === 'string' ? event.type : undefined
}
async function connect(): Promise<void> {
  const forPdf = pdfMode.value, mode = form.mode
  let unitId = form.mode === 'open' ? form.remoteUnitId.trim() : props.unitId
  if (!unitId && form.mode !== 'external') throw new Error('请输入共享文档标识。')
  let current = plugin.value
  if (!current) {
    const bearer = form.token
    current = new OfficeServerPlugin(props.studio, { baseUrl: form.baseUrl, token: () => bearer,
      onEvents: (id, events, resyncRequired) => {
        if (!props.open || id !== props.unitId) return
        const types = new Set(events.map(eventType))
        if (resyncRequired || types.has('embedding')) embeddingGeneration.value++
        if (resyncRequired || types.has('job') || types.has('comments') || types.has('revision') || types.has('permissions')) {
          clearTimeout(refreshTimer)
          refreshTimer = setTimeout(() => { void refresh().catch(reason => { error.value = message(reason) }) }, 250)
        }
      },
    })
    plugin.value = current
  }
  try {
    if (form.mode === 'external') unitId = await current.acceptExternalAccess(form.displayName)
    if (forPdf) {
      const options = { server: current.client }
      if (mode === 'open' || mode === 'external') {
        const pdf = await pdfServer.value.load(unitId, options)
        boundPdfs.add(unitId)
        emit('pdfOpened', pdf)
      } else {
        await pdfServer.value.persist(unitId, options)
        boundPdfs.add(unitId)
      }
    } else {
      if (props.studio.needsServerIdentity) await current.signIn()
      if (form.mode === 'open' || form.mode === 'external') await current.open(unitId, { resetLocalHistory: form.resetHistory })
      else await current.connect(unitId, { create: form.mode === 'create', keepLocal: form.mode === 'merge', resetLocalHistory: form.resetHistory })
      const model = props.studio.getWorkbookModel(unitId) ?? props.studio.getDocumentModel(unitId)
      if (props.requestedUnitId === unitId && props.requestedUnitType !== undefined
        && model?.kind !== (props.requestedUnitType === 1 ? 'document' : 'workbook')) throw new Error('共享文档的实际类型与打开链接不一致。')
      await current.refresh(unitId)
    }
    form.token = ''
    try { localStorage.setItem('officeStudio.serviceEndpoint', form.baseUrl) } catch { /* Opening a Unit never requires browser storage. */ }
    emit('connection', current)
  } catch (reason) {
    if (!boundPdfs.size && !current.session(unitId) && !Object.keys(current.state.connections).some(id => current?.session(id))) {
      current.dispose()
      plugin.value = undefined
    }
    throw reason
  }
}
async function copyPdfLink(): Promise<void> {
  const id = props.unitId, current = pdfBinding.value
  if (!current?.policy.capabilities.view) return
  current.current()
  const url = new URL(location.pathname, location.origin)
  url.searchParams.set('unit', id)
  url.searchParams.set('type', 'pdf')
  await navigator.clipboard.writeText(url.href)
  if (props.unitId === id && pdfBinding.value === current) linkCopied.value = true
}
function disconnect(): void {
  historyTarget.value = undefined
  clearTimeout(refreshTimer)
  if (pdfMode.value) { pdfServer.value.disconnect(props.unitId); boundPdfs.delete(props.unitId) }
  else plugin.value?.disconnect(props.unitId)
}
async function disconnectPdfSafely(): Promise<void> {
  const id = props.unitId, binding = pdfBinding.value
  if (!binding?.session) return
  await pdfServer.value.flush(id)
  if (props.unitId !== id || pdfBinding.value !== binding) return
  if (!binding.session.state.durable) throw new Error('待同步的 PDF 编辑还未写入本地日志。')
  disconnect()
}
function disconnectAll(): void {
  historyTarget.value = undefined
  clearTimeout(refreshTimer)
  for (const id of boundPdfs) { if (!props.studio.isDisposed) pdfServer.value.disconnect(id) }
  boundPdfs.clear()
  plugin.value?.dispose()
  plugin.value = undefined
  form.token = ''
  emit('connection', undefined)
}
async function replacePermissions(unitId: string, generation: number, grants: OfficeServerGrant[]): Promise<void> {
  if (unitId !== props.unitId) throw new Error('共享权限的文档已切换。')
  if (pdfMode.value) return pdfServer.value.replacePermissions(unitId, generation, grants)
  const current = plugin.value
  if (!current) throw new Error('共享权限的文档已切换。')
  await current.replacePermissions(unitId, generation, grants)
}
function historyCurrent(): boolean {
  const target = historyTarget.value
  return !disposed && props.open && !!target && plugin.value === target.plugin && props.unitId === target.unitId
    && target.plugin.session(target.unitId) === target.owner && policy.value?.capabilities.view === true
}
function previewVersion(revision: number): void {
  const current = plugin.value, owner = current?.session(props.unitId)
  if (!current || !owner || !policy.value?.capabilities.view) return
  historyTarget.value = { plugin: current, owner, unitId: props.unitId, sourceRevision: revision }
}
async function compareVersion(fromRevision: number): Promise<void> {
  const current = plugin.value, unitId = props.unitId, owner = current?.session(unitId)
  if (!current || !owner || !policy.value?.capabilities.view) return
  await current.flush(unitId)
  if (disposed || plugin.value !== current || props.unitId !== unitId || current.session(unitId) !== owner) return
  historyTarget.value = { plugin: current, owner, unitId, sourceRevision: owner.state.serverRevision, fromRevision }
}
function viewComparison(job: OfficeServerJob): void {
  const current = plugin.value, owner = current?.session(job.unitId)
  if (!current || !owner || job.kind.kind !== 'revisionDiff' || !policy.value?.capabilities.view || job.unitId !== props.unitId) return
  historyTarget.value = { plugin: current, owner, unitId: job.unitId, sourceRevision: job.sourceRevision, fromRevision: job.kind.fromRevision, jobId: job.jobId }
}
async function loadMoreHistory(): Promise<void> { await plugin.value?.loadMoreHistory(props.unitId) }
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
  const value = await current.client.downloadJobResult(job.unitId, job.jobId), url = URL.createObjectURL(new Blob([JSON.stringify(value, null, 2)], { type: 'application/json' }))
  try {
    const link = document.createElement('a'); link.href = url; link.download = `office-${job.kind.kind}-${job.sourceRevision}.json`; link.click()
  } finally { setTimeout(() => URL.revokeObjectURL(url), 1000) }
}
function confirmRestore(revision: number): void {
  const current = plugin.value, owner = current?.session(props.unitId)
  if (!current || !owner || !policy.value?.capabilities.restore || revision === owner.state.serverRevision) return
  historyTarget.value = undefined
  restoreTarget.value = { plugin: current, owner, unitId: props.unitId, revision }
}
async function restore(): Promise<void> {
  const target = restoreTarget.value
  if (!target || plugin.value !== target.plugin || props.unitId !== target.unitId
    || target.plugin.session(target.unitId) !== target.owner || !policy.value?.capabilities.restore) return
  await target.plugin.restore(target.unitId, target.revision)
  if (restoreTarget.value === target) restoreTarget.value = undefined
}
async function resolveConflict(): Promise<void> {
  if (pdfMode.value) {
    const session = pdfBinding.value?.session, choice = conflictChoice.value
    if (!session || !choice) return
    await session.resolveConflict(choice)
    conflictChoice.value = undefined
    return
  }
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
function revisionLabel(version: SyncVersion): string {
  return [`版本 ${version.revision}`, versionTime.value.format(version.timestamp), version.userId, version.label].filter(Boolean).join(' · ')
}
watch(() => [props.open, props.unitId] as const, () => {
  linkCopied.value = false
  restoreTarget.value = undefined; historyTarget.value = undefined; versionPage.value = 1; conflictChoice.value = undefined; comparisonRevision.value = undefined; clearTimeout(refreshTimer)
  if (props.open && plugin.value?.session(props.unitId)) void run(refresh)
})
watch(() => props.requestedUnitId, id => {
  if (id && !busy.value) { form.mode = 'open'; form.remoteUnitId = id }
}, { immediate: true })
watch(pdfMode, pdf => { if (pdf && form.mode === 'merge') form.mode = 'create' })
watch(() => policy.value?.capabilities.view, allowed => { if (allowed === false) historyTarget.value = undefined })
watch(() => policy.value?.capabilities.restore, allowed => { if (allowed === false) restoreTarget.value = undefined })
watch(() => versions.value.length, count => { versionPage.value = Math.min(versionPage.value, Math.max(1, Math.ceil(count / 10))) })
onBeforeUnmount(() => { disposed = true; disconnectAll() })
</script>

<template>
  <Drawer :open="open" title="协作与版本" :size="460" :styles="{ body: { padding: token.paddingLG + 'px' } }" @update:open="emit('update:open', $event)">
    <Alert v-if="error" type="error" :message="error" show-icon closable @close="error = ''" />
    <p><Tag :color="state?.status === 'ready' ? 'success' : state?.status === 'conflict' || state?.status === 'error' ? 'error' : 'default'">{{ statusLabel }}</Tag></p>
    <Form v-if="!state || state.status === 'closed'" :model="form" layout="vertical" @finish="run(connect)">
      <FormItem label="服务地址" name="baseUrl" required><Input v-model:value="form.baseUrl" :disabled="busy || !!plugin" autocomplete="url" /></FormItem>
      <FormItem v-if="!plugin" label="访问凭据" name="token" required><Input.Password v-model:value="form.token" :disabled="busy" autocomplete="off" /></FormItem>
      <FormItem label="连接方式" name="mode"><Select v-model:value="form.mode" :disabled="busy" :options="modeOptions" /></FormItem>
      <FormItem v-if="form.mode === 'external'" label="我的显示名称" name="displayName" required><Input v-model:value="form.displayName" :maxlength="127" :disabled="busy" autocomplete="nickname" /></FormItem>
      <FormItem v-if="form.mode === 'open'" label="共享文档标识" name="remoteUnitId" required><Input v-model:value="form.remoteUnitId" :disabled="busy" :maxlength="256" /></FormItem>
      <FormItem v-if="!pdfMode" name="resetHistory"><Checkbox v-model:checked="form.resetHistory" :disabled="busy">接入时重置现有撤销历史，保留文档内容</Checkbox></FormItem>
      <p v-if="!studio.needsServerIdentity" :style="{ color: token.colorTextSecondary }">当前工作台用户 {{ studio.currentUserId }}</p>
      <Button type="primary" html-type="submit" :loading="busy">连接当前文档</Button>
    </Form>
    <template v-else-if="pdfMode">
      <Form layout="vertical"><FormItem label="共享 PDF 标识"><Input :value="unitId" readonly /></FormItem></Form>
      <p role="status">已确认版本 {{ state.serverRevision }} · 待确认 {{ state.pendingCount }} 项 · {{ state.durable ? '本地日志已保存' : '正在保存本地日志' }}</p>
      <Alert v-if="state.error" type="error" :message="state.error.message" show-icon />
      <Space wrap>
        <Button :disabled="busy" @click="run(async () => { await pdfBinding?.session?.flush() })">立即同步</Button>
        <Button v-if="state.status === 'offline' || state.status === 'error'" :disabled="busy" @click="run(async () => { await pdfBinding?.session?.retry() })">重试连接</Button>
        <Button :disabled="busy || !policy?.capabilities.view" @click="run(copyPdfLink)">{{ linkCopied ? '链接已复制' : '复制共享链接' }}</Button>
        <Button :disabled="busy" @click="run(disconnectPdfSafely)">断开当前文档</Button>
        <Button v-if="state.status === 'conflict'" :disabled="busy" @click="conflictChoice = 'remote'">采用服务版本</Button>
        <Button v-if="state.status === 'conflict'" :disabled="busy || !policy?.capabilities.edit" @click="conflictChoice = 'local'">以当前内容合并</Button>
      </Space>
      <template v-if="policy?.capabilities.view && pdfBinding?.members?.length">
        <Divider title-placement="start">在线协作者</Divider>
        <Space wrap>
          <Tag v-for="member in pdfBinding.members" :key="presenceKey(member)">{{ member.displayName }}</Tag>
        </Space>
      </template>
      <template v-if="policy?.canManage">
        <Divider title-placement="start">共享权限</Divider>
        <OfficeServerPermissions :policy="policy" :sheets="[]" :replace="replacePermissions" />
      </template>
      <template v-if="open && policy?.capabilities.view && policy.capabilities.chat && pdfBinding?.session">
        <Divider title-placement="start">协作聊天</Divider>
        <OfficeServerChat :key="unitId + ':pdf-chat'" :studio="studio" :connect="() => pdfServer.chat(unitId)" :chat-state="pdfBinding.chatState"
          :can-chat="policy.capabilities.chat" :unit-id="unitId" :locale="studio.regionalSettings.locale.value" :visible="open" />
      </template>
    </template>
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
      <Divider title-placement="start">在线协作者</Divider>
      <Listy v-if="members.length" :items="members" :row-key="presenceKey" :row-hoverable="false">
        <template #itemRender="member">
          <Space>
            <Avatar size="small" :style="{ backgroundColor: officePresenceColor(member.userId), color: token.colorWhite }">{{ Array.from(member.displayName)[0] }}</Avatar>
            <span>{{ member.displayName }}</span>
          </Space>
        </template>
      </Listy>
      <Empty v-else description="当前没有其他协作者在线" :image="Empty.PRESENTED_IMAGE_SIMPLE" />
      <template v-if="policy?.capabilities.view && !plugin?.state.blockedViews[unitId]">
        <Divider title-placement="start">文档成员</Divider>
        <OfficeServerMembers v-if="plugin" :key="unitId + ':members'" :plugin="plugin" :unit-id="unitId" />
        <Divider title-placement="start">共享权限</Divider>
        <OfficeServerPermissions :key="unitId" :policy="policy" :sheets="permissionSheets" :replace="replacePermissions" :members="plugin?.state.directories[unitId]?.members" />
        <Divider v-if="policy.capabilities.manage || plugin?.state.identities[unitId]?.externalAccess" title-placement="start">外部用户访问</Divider>
        <OfficeServerExternalAccess v-if="plugin && (policy.capabilities.manage || plugin.state.identities[unitId]?.externalAccess)" :key="unitId" :plugin="plugin" :unit-id="unitId" :locale="studio.regionalSettings.locale.value" />
      </template>
      <template v-if="plugin && policy?.capabilities.view && !plugin.state.blockedViews[unitId] && state.error?.status !== 401 && state.error?.status !== 403">
        <template v-if="policy.capabilities.chat">
          <Divider>聊天<template v-if="plugin.state.chat[unitId]?.unreadCount"> · {{ plugin.state.chat[unitId]?.unreadCount }} 条未读</template></Divider>
          <OfficeServerChat :key="unitId + ':chat'" :plugin="plugin" :unit-id="unitId" :locale="studio.regionalSettings.locale.value" :visible="open" />
        </template>
        <Divider title-placement="start">嵌入文档</Divider>
        <OfficeServerEmbeddings :key="unitId" :plugin="plugin" :unit-id="unitId" :enabled="open"
          :can-edit="policy.capabilities.edit" :can-copy="policy.capabilities.copy" :generation="embeddingGeneration"
          @attached="emit('update:open', false)" />
      </template>
      <Divider title-placement="start">历史版本</Divider>
      <Listy :items="visibleVersions" :group="versionGroup" row-key="revision" :row-hoverable="false">
        <template #itemRender="item">
          <Flex align="center" justify="space-between" :gap="8" wrap>
            <span>{{ revisionLabel(item) }}</span>
            <Space wrap>
              <Button size="small" :disabled="busy || !policy?.capabilities.view" @click="previewVersion(item.revision)">预览</Button>
              <Button size="small" :disabled="busy || !policy?.capabilities.view" @click="run(() => compareVersion(item.revision))">对比</Button>
              <Button size="small" :disabled="busy || !policy?.capabilities.restore || item.revision === state.serverRevision" @click="confirmRestore(item.revision)">恢复</Button>
            </Space>
          </Flex>
        </template>
      </Listy>
      <Pagination v-if="versions.length > 10" v-model:current="versionPage" :page-size="10" :total="versions.length" :show-size-changer="false" size="small" />
      <Button v-if="historyHasMore" :loading="historyLoading" :disabled="busy" @click="run(loadMoreHistory)">加载更早版本</Button>
      <Empty v-if="!versions.length" description="暂无历史版本" :image="Empty.PRESENTED_IMAGE_SIMPLE" />
      <Divider title-placement="start">同步作业</Divider>
      <Space wrap>
        <Button :disabled="busy || !policy?.capabilities.export" @click="run(() => createJob({ kind: 'snapshot' }))">保存版本快照</Button>
        <Button :disabled="busy || !policy?.capabilities.export" @click="run(() => createJob({ kind: 'mediaManifest' }))">生成媒体清单</Button>
      </Space>
      <Form :model="{ comparisonRevision }" layout="vertical" @finish="comparisonRevision !== undefined && run(() => compareVersion(comparisonRevision!))">
        <FormItem label="与历史版本比较" name="comparisonRevision"><Select v-model:value="comparisonRevision" :disabled="busy" :options="versions.map(item => ({ value: item.revision, label: '版本 ' + item.revision }))" /></FormItem>
        <Button html-type="submit" :disabled="busy || comparisonRevision === undefined || !policy?.capabilities.view">查看版本差异</Button>
      </Form>
      <Listy :items="jobs" row-key="jobId" :row-hoverable="false">
        <template #itemRender="item">
          <Flex align="center" justify="space-between" :gap="8" wrap>
            <div :style="{ minWidth: 0, flex: '1 1 160px' }">
              <span>{{ item.kind.kind === 'snapshot' ? '版本快照' : item.kind.kind === 'revisionDiff' ? '版本差异' : '媒体清单' }} · {{ jobStatusLabel(item.status) }}</span>
              <Progress v-if="item.total" :percent="Math.min(100, Math.round(item.completed / item.total * 100))" size="small" />
              <p v-if="item.error">{{ item.error.message }}</p>
            </div>
            <Space wrap>
              <Button v-if="item.status === 'queued' || item.status === 'running'" size="small" :disabled="busy" @click="run(() => cancelJob(item))">取消</Button>
              <Button v-if="item.status === 'succeeded' && item.kind.kind === 'revisionDiff'" size="small" :disabled="busy || !policy?.capabilities.view" @click="viewComparison(item)">查看</Button>
              <Button v-if="item.status === 'succeeded'" size="small" :disabled="busy || !policy?.capabilities.export" @click="run(() => downloadResult(item))">下载结果</Button>
            </Space>
          </Flex>
        </template>
      </Listy>
      <template v-if="plugin && policy?.capabilities.view && state.error?.status !== 401 && state.error?.status !== 403">
        <Divider title-placement="start">文档评论</Divider>
        <OfficeServerThreads :key="unitId" :plugin="plugin" :unit-id="unitId" :comments="comments"
          :can-write="canWriteComment" :can-manage="policy.canManage" @locate="emit('update:open', false)" />
      </template>
    </template>
    <Divider v-if="plugin" /><Button v-if="plugin" :disabled="busy" @click="disconnectAll">退出服务连接</Button>
    <Modal :open="!!restoreTarget" title="恢复历史版本" ok-text="恢复" cancel-text="取消" :confirm-loading="busy" @ok="run(restore)" @cancel="restoreTarget = undefined"><p>将版本 {{ restoreTarget?.revision }} 的内容保存为新版本，现有版本记录会保留。</p></Modal>
    <Modal :open="!!conflictChoice" title="处理同步冲突" ok-text="应用" cancel-text="取消" :confirm-loading="busy" @ok="run(resolveConflict)" @cancel="conflictChoice = undefined">
      <p>{{ conflictChoice === 'remote' ? '采用当前服务端版本。本地内容和未确认事务会先保存在离线恢复记录中。' : '以当前工作台内容生成新的合并事务，服务端版本记录会保留。本地内容和原事务会先保存为恢复记录。' }}</p>
      <p v-if="conflictMembers.length > 1">此选择会同时应用到关联文档：{{ conflictMembers.join('、') }}。</p>
    </Modal>
    <OfficeHistoryViewer v-if="historyTarget" :open="true" :studio="studio" :client="historyTarget.plugin.client" :unit-id="historyTarget.unitId" :source-revision="historyTarget.sourceRevision"
      :from-revision="historyTarget.fromRevision" :job-id="historyTarget.jobId" :versions="versions" :owner="historyTarget.owner" :current="historyCurrent"
      :user-id="studio.currentUserId" :permission-admin-user-id="studio.permissionAdminUserId" :can-copy="policy?.capabilities.copy === true" :locale="studio.regionalSettings.locale.value"
      :history-has-more="historyHasMore" :history-loading="historyLoading" :load-more-history="loadMoreHistory"
      :can-restore="policy?.capabilities.restore === true" :current-revision="state?.serverRevision" @restore="confirmRestore"
      @update:open="value => { if (!value) historyTarget = undefined }" />
  </Drawer>
</template>
