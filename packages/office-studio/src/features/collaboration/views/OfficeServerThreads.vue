<script setup lang="ts">
import { Alert, Button, Checkbox, Empty, Form, FormItem, Input, Listy, Modal, Select, Space, Tag, theme } from 'antdv-next'
import { computed, ref, shallowRef } from 'vue'
import type { OfficeServerPlugin } from '../office-server-plugin'
import type { OfficeServerComment, OfficeServerCommentAnchor, OfficeServerCommentWrite } from '../office-server-protocol'
import { captureOfficeServerCommentAnchor, officeServerThreads, visitOfficeServerCommentAnchor } from '../office-server-threads'

const props = defineProps<{
  plugin: OfficeServerPlugin
  unitId: string
  comments: readonly OfficeServerComment[]
  canWrite: boolean
  canManage: boolean
}>()
const emit = defineEmits<{ locate: [] }>()
const { token } = theme.useToken()
type EditMode = 'create' | 'reply' | 'edit' | 'delete'
const draft = shallowRef<{ mode: EditMode; commentId: string; target?: OfficeServerComment; anchor?: OfficeServerCommentAnchor; revision: number }>()
const filter = ref('all')
const body = ref(''), attach = ref(false), busy = ref(false), error = ref(''), draftError = ref('')
const visible = computed(() => officeServerThreads(props.comments).filter(thread =>
  filter.value === 'all' || thread.root.resolved === (filter.value === 'resolved')))
const title = computed(() => ({ create: '添加评论', reply: '回复评论', edit: '编辑评论', delete: '删除评论' })[draft.value?.mode ?? 'create'])
const filters = [{ value: 'all', label: '所有评论' }, { value: 'open', label: '未解决' }, { value: 'resolved', label: '已解决' }]

function canEdit(item: OfficeServerComment): boolean {
  return props.canWrite && !item.deleted && (props.canManage || item.userId === props.plugin.studio.currentUserId)
}
function message(reason: unknown): string {
  return reason instanceof Error ? reason.message : '评论操作失败。'
}
function readyRevision(): number | undefined {
  const state = props.plugin.session(props.unitId)?.state
  return state?.status === 'ready' && state.pendingCount === 0 ? state.serverRevision : undefined
}
function open(mode: EditMode, target?: OfficeServerComment): void {
  if (busy.value || !props.canWrite || (mode === 'edit' || mode === 'delete') && (!target || !canEdit(target))) return
  const session = props.plugin.session(props.unitId)
  if (!session) return
  try {
    const anchor = mode === 'create' && readyRevision() !== undefined
      ? captureOfficeServerCommentAnchor(props.plugin.studio, props.unitId) : undefined
    draft.value = { mode, commentId: mode === 'create' || mode === 'reply' ? crypto.randomUUID() : target!.commentId,
      target, anchor, revision: session.state.serverRevision }
    body.value = mode === 'edit' ? target?.body ?? '' : ''
    attach.value = anchor !== undefined
    draftError.value = ''
    error.value = ''
  } catch (reason) { error.value = message(reason) }
}
function cancel(): void {
  if (!busy.value) draft.value = undefined
}
async function save(): Promise<void> {
  const opened = draft.value
  if (!opened || !props.canWrite || busy.value) return
  const { plugin, unitId } = props, owner = plugin.session(unitId)
  if (!owner) return
  busy.value = true
  try {
    await plugin.flush(unitId)
    if (owner !== plugin.session(unitId) || props.plugin !== plugin || props.unitId !== unitId || !props.canWrite) return
    const revision = readyRevision()
    if (revision === undefined || attach.value && opened.revision !== revision) throw new Error('确认版本已改变，请重新打开评论。')
    const value = body.value.trim()
    if (opened.mode !== 'delete' && (!value || new TextEncoder().encode(value).length > 65_536)) throw new Error('评论正文需要为 1 到 65536 个 UTF-8 字节。')
    let input: OfficeServerCommentWrite
    if (opened.mode === 'edit' || opened.mode === 'delete') {
      if (!opened.target || !canEdit(opened.target)) throw new Error('当前用户无法修改此评论。')
      input = { commentId: opened.target.commentId, sourceRevision: revision, expectedUpdatedAt: opened.target.updatedAt,
        ...(opened.mode === 'delete' ? { deleted: true } : { body: value }) }
    } else {
      input = { commentId: opened.commentId, sourceRevision: revision, body: value,
        ...(opened.mode === 'reply' && opened.target ? { threadId: opened.target.threadId } : {}),
        ...(attach.value && opened.anchor ? { anchor: opened.anchor } : {}) }
    }
    draftError.value = ''
    await plugin.client.writeComment(unitId, input)
    if (draft.value === opened) draft.value = undefined
    await plugin.refresh(unitId)
  } catch (reason) {
    if (draft.value === opened) draftError.value = message(reason)
    else error.value = message(reason)
  } finally { busy.value = false }
}
async function changeResolved(item: OfficeServerComment): Promise<void> {
  const revision = readyRevision()
  if (!props.canWrite || revision === undefined || busy.value || item.deleted) return
  busy.value = true
  error.value = ''
  try {
    await props.plugin.client.writeComment(props.unitId, { commentId: item.commentId, resolved: !item.resolved,
      sourceRevision: revision, expectedUpdatedAt: item.updatedAt })
    await props.plugin.refresh(props.unitId)
  } catch (reason) { error.value = message(reason) }
  finally { busy.value = false }
}
function locate(item: OfficeServerComment): void {
  error.value = ''
  try {
    if (readyRevision() !== item.sourceRevision || !visitOfficeServerCommentAnchor(props.plugin.studio, item)) throw new Error('当前确认版本没有可定位的原评论位置。')
    emit('locate')
  } catch (reason) { error.value = message(reason) }
}
</script>

<template>
  <Alert v-if="error" type="error" show-icon :message="error" />
  <Space wrap align="end">
    <Form layout="vertical"><FormItem label="显示评论"><Select v-model:value="filter" :options="filters" /></FormItem></Form>
    <Button v-if="canWrite" size="small" :disabled="busy" @click="open('create')">添加评论</Button>
  </Space>
  <Listy v-if="visible.length" :items="visible" row-key="id" :row-hoverable="false">
    <template #itemRender="thread">
      <section class="server-thread">
        <Space wrap>
          <span :style="{ color: token.colorTextSecondary }">{{ thread.root.userId }}</span>
          <Tag v-if="thread.root.resolved" color="success">已解决</Tag>
          <Tag v-if="thread.root.anchor?.orphaned" color="warning">原位置已移除</Tag>
          <Button v-else-if="thread.root.anchor" size="small" type="link" @click="locate(thread.root)">定位</Button>
        </Space>
        <p class="server-comment-body">{{ thread.root.deleted ? '评论已删除' : thread.root.body }}</p>
        <Space v-if="!thread.root.deleted" wrap>
          <Button v-if="canWrite" size="small" :disabled="busy || thread.root.resolved" @click="open('reply', thread.root)">回复</Button>
          <Button v-if="!thread.root.resolved && canEdit(thread.root)" size="small" :disabled="busy" @click="open('edit', thread.root)">编辑</Button>
          <Button v-if="canWrite" size="small" :disabled="busy" @click="changeResolved(thread.root)">{{ thread.root.resolved ? '重新打开' : '解决' }}</Button>
          <Button v-if="!thread.root.resolved && canEdit(thread.root)" size="small" danger :disabled="busy" @click="open('delete', thread.root)">删除</Button>
        </Space>
        <Listy v-if="thread.replies.length" :items="thread.replies" row-key="commentId" :row-hoverable="false" class="server-thread-replies">
          <template #itemRender="reply">
            <div>
              <span :style="{ color: token.colorTextSecondary }">{{ reply.userId }}</span>
              <p class="server-comment-body">{{ reply.body }}</p>
              <Space v-if="!thread.root.resolved && canEdit(reply)">
                <Button size="small" :disabled="busy" @click="open('edit', reply)">编辑</Button>
                <Button size="small" danger :disabled="busy" @click="open('delete', reply)">删除</Button>
              </Space>
            </div>
          </template>
        </Listy>
      </section>
    </template>
  </Listy>
  <Empty v-else :image="Empty.PRESENTED_IMAGE_SIMPLE" description="没有匹配的评论" />
  <Modal :open="!!draft" :title="title" :confirm-loading="busy" :mask-closable="false" :keyboard="!busy"
    :ok-text="draft?.mode === 'delete' ? '删除' : '保存'" :ok-button-props="{ disabled: !canWrite, danger: draft?.mode === 'delete' }"
    @ok="save" @cancel="cancel">
    <Alert v-if="draftError" type="error" show-icon :message="draftError" />
    <p v-if="draft?.mode === 'delete'">删除这条评论？</p>
    <Form v-else :model="{ body, attach }" :disabled="busy || !canWrite" layout="vertical" @finish="save">
      <FormItem label="评论正文" name="body" required><Input.TextArea v-model:value="body" :maxlength="65536" :auto-size="{ minRows: 3, maxRows: 8 }" /></FormItem>
      <FormItem v-if="draft?.anchor" name="attach"><Checkbox v-model:checked="attach">关联当前选区</Checkbox></FormItem>
    </Form>
  </Modal>
</template>

<style scoped>
.server-comment-body { white-space: pre-wrap; overflow-wrap: anywhere; margin-block: 4px; }
.server-thread { padding-block: 8px; }
.server-thread-replies { margin-inline-start: 16px; }
</style>
