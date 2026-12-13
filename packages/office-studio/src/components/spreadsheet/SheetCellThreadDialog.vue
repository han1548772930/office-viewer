<script setup lang="ts">
import SheetThreadMessageText from './SheetThreadMessageText.vue'
import { computed, reactive, ref, watch } from 'vue'
import { Alert, Button, Form, FormItem, Modal, Popconfirm, Select, Space, Tag, TextArea } from 'antdv-next'
import { retainSheetThreadMentions, SHEET_CELL_THREAD_TEXT_LIMIT, sheetThreadMessages,
  type SheetCellThread, type SheetCellThreadMention, type SheetCellThreadMessage, type SheetCellThreadPerson } from '../../domain/sheet-cell-threads'
import { canEditSheetThreadMessage, type SheetCellThreadChange } from '../../features/sheet-workbench/sheet-cell-thread-edit'

import { sheetThreadAuthorReply, insertSheetThreadMention, sheetThreadTextOffset, sheetThreadDomMentions, sheetThreadEditMentions } from '../../features/sheet-workbench/sheet-thread-mention-insert'
import { useSheetCommentInput } from './use-sheet-comment-input'

const props = defineProps<{ open: boolean; ownerId?: number; address?: string; thread?: SheetCellThread; editable: boolean; userId: string;
  anchors: string[]; people: SheetCellThreadPerson[]; error?: string }>()
const emit = defineEmits<{ close: [ownerId?: number]; closed: []; change: [change: SheetCellThreadChange, ownerId?: number]; select: [key: string] }>()
const draft = reactive<{ text: string; mentions: SheetCellThreadMention[] }>({ text: '', mentions: [] })
const editingId = ref<string>(), mentionPersonId = ref<string>()
const messages = computed(() => props.thread ? sheetThreadMessages(props.thread) : [])
const peopleOptions = computed(() => props.people.map(person => ({ value: person.id, label: person.displayName || person.userId || person.id })))
const authors = computed(() => new Map(props.people.map(person => [person.id, person])))
const composeLabel = computed(() => editingId.value ? '编辑评论' : props.thread ? '回复评论' : '评论内容')
const canWrite = computed(() => props.open && props.editable && !props.thread?.resolved)

const { field, session, busy, reset, focus, submit, composition, keydown } = useSheetCommentInput(() => canWrite.value)
let pendingReply: { text: string; mentions: SheetCellThreadMention[]; personId?: string } | undefined
let editRange: { start: number; end: number; type: string; prior: string } | undefined
function rememberRange(event: Event) {
  const area = event.target as HTMLTextAreaElement
  if (!canWrite.value || area.tagName !== 'TEXTAREA' || !field.value?.contains(area)) return
  editRange = { start: area.selectionStart, end: area.selectionEnd, type: (event as InputEvent).inputType, prior: area.value }
}
function resetDraft(): void {
  editRange = undefined
  reset()
  editingId.value = undefined; draft.text = ''; draft.mentions = []; mentionPersonId.value = undefined
}
watch(() => [props.open, props.ownerId, props.address, props.thread, props.editable, props.userId, props.thread?.resolved] as const, () => {
  pendingReply = undefined
  resetDraft()
  if (canWrite.value) focus()
}, { immediate: true, flush: 'sync' })
function setText(value?: string | number): void {
  if (!canWrite.value) return
  const text = String(value ?? '')
  const previous = draft.text.replace(/\r\n?/g, '\n')
  const mentions = sheetThreadDomMentions(draft.text, draft.mentions)
  const selection = editRange
  editRange = undefined
  draft.mentions = (selection?.prior === previous ? sheetThreadEditMentions(previous, text, mentions, selection) : undefined)
    ?? retainSheetThreadMentions(previous, text, mentions) ?? []
  draft.text = text
}
function addMention(): void {
  if (busy.value || !canWrite.value) return
  const person = props.people.find(item => item.id === mentionPersonId.value)
  const area = field.value?.querySelector('textarea')
  if (!person || !area || area.value !== draft.text.replace(/\r\n?/g, '\n')) return
  const next = insertSheetThreadMention(draft.text, draft.mentions, sheetThreadTextOffset(draft.text, area.selectionStart),
    sheetThreadTextOffset(draft.text, area.selectionEnd), person)
  if (!next) return
  editRange = undefined
  draft.text = next.text; draft.mentions = next.mentions
  mentionPersonId.value = undefined
  focus(next.caret)
}
function replyTo(message: SheetCellThreadMessage): void {
  if (!canWrite.value || busy.value || editingId.value || !messages.value.includes(message)) return
  const next = sheetThreadAuthorReply(props.thread, message.id, props.people)
  if (!next) return
  resetDraft()
  draft.text = next.text
  draft.mentions = next.mentions
  focus(next.caret)
}
function beginEdit(message: SheetCellThreadMessage): void {
  if (busy.value || !canWrite.value || !messages.value.includes(message) || !canEditSheetThreadMessage(message, props.userId)) return
  if (!editingId.value) pendingReply = { text: draft.text, mentions: [...draft.mentions], personId: mentionPersonId.value }
  resetDraft()
  editingId.value = message.id; draft.text = message.text; draft.mentions = [...(message.mentions ?? [])]
  focus()
}
function cancelDraft(): void {
  if (busy.value || !canWrite.value) return
  if (!props.thread) { emit('close', props.ownerId); return }
  const prior = editingId.value ? pendingReply : undefined
  pendingReply = undefined
  resetDraft()
  if (prior) {
    draft.text = prior.text
    draft.mentions = prior.mentions
    if (prior.personId && authors.value.has(prior.personId)) mentionPersonId.value = prior.personId
  }
  focus()
}
function change(action: SheetCellThreadChange): void {
  if (!props.open || !props.editable) return
  if (action.kind === 'remove' && (!messages.value.some(message => message.id === action.messageId)
    || props.thread?.resolved && props.thread.root.id !== action.messageId)) return
  submit(() => emit('change', action, props.ownerId))
}
function save(): void {
  if (!canWrite.value || !draft.text.trim() || draft.text.length > SHEET_CELL_THREAD_TEXT_LIMIT) return
  const id = editingId.value
  if (id && !messages.value.some(message => message.id === id && canEditSheetThreadMessage(message, props.userId))) return
  const content = { text: draft.text, mentions: [...draft.mentions] }
  change(editingId.value ? { kind: 'edit', messageId: editingId.value, ...content }
    : { kind: props.thread ? 'reply' : 'create', ...content })
}
</script>

<template>
  <Modal :keyboard="!busy" :closable="{ afterClose: () => !props.open && emit('closed') }" :open="open" :title="[thread ? '线程评论' : '新建评论', address].filter(Boolean).join(' · ')"
    :width="560" :mask="{ closable: false }" @cancel="!busy && emit('close', props.ownerId)">
    <Alert v-if="error" :message="error" type="error" show-icon />
    <Form v-if="anchors.length > 1" layout="vertical">
      <FormItem label="合并区域中的评论">
        <Select :disabled="busy" :value="address" :options="anchors.map(key => ({ value: key, label: key }))" aria-label="评论锚点" @change="value => !busy && typeof value === 'string' && emit('select', value)" />
      </FormItem>
    </Form>
    <Space v-if="thread" class="sheet-thread__status" wrap>
      <Tag :color="thread.resolved ? 'default' : 'processing'">{{ thread.resolved ? '已解决' : '未解决' }}</Tag>
      <Button v-if="editable" size="small" :disabled="busy" @click="change({ kind: 'resolve', resolved: !thread.resolved })">{{ thread.resolved ? '重新打开' : '解决评论' }}</Button>
    </Space>
    <ol v-if="messages.length" class="sheet-thread__messages" aria-label="评论消息">
      <li v-for="(message, index) in messages" :key="message.id" class="sheet-thread__message">
        <Space wrap>
          <strong>{{ message.author.displayName || message.author.userId || '未知作者' }}</strong>
          <time v-if="message.date" :datetime="message.date">{{ message.date }}</time>
          <Button v-if="canWrite && !editingId && authors.has(message.author.id)" class="sheet-thread__reply" size="small" type="link"
            :aria-label="`回复 ${message.author.displayName || message.author.userId || message.author.id}`" :disabled="busy" @click="replyTo(message)">回复</Button>
          <Button v-if="canWrite && canEditSheetThreadMessage(message, userId)" size="small" type="link" :disabled="busy" @click="beginEdit(message)">编辑</Button>
          <Popconfirm v-if="editable && (index === 0 || canWrite)" :title="index === 0 ? '删除整个线程及其回复？' : '删除这条回复？'" ok-text="删除" cancel-text="取消"
            @confirm="change({ kind: 'remove', messageId: message.id })">
            <Button size="small" type="link" :disabled="busy" danger>删除</Button>
          </Popconfirm>
        </Space>
        <p class="sheet-thread__text"><SheetThreadMessageText :message="message" /></p>
      </li>
    </ol>
    <Form v-if="canWrite" :model="draft" layout="vertical">
      <div :key="session" ref="field" @beforeinput.capture="rememberRange" @compositionstart.capture="composition" @compositionend.capture="composition" @keydown="keydown">
        <FormItem name="text" :label="composeLabel">
          <TextArea :value="draft.text" :aria-label="composeLabel" :rows="3" :maxlength="SHEET_CELL_THREAD_TEXT_LIMIT" @update:value="setText" />
        </FormItem>
      </div>
      <FormItem v-if="peopleOptions.length" label="提及人员">
        <Space wrap>
          <Select v-model:value="mentionPersonId" aria-label="提及人员" :disabled="busy" :options="peopleOptions" placeholder="选择人员" style="min-width: 160px" />
          <Button :disabled="busy || !mentionPersonId" @click="addMention">插入提及</Button>
        </Space>
      </FormItem>
      <Space>
        <Button :disabled="busy" @click="cancelDraft">{{ editingId ? '取消编辑' : thread ? '取消回复' : '取消评论' }}</Button>
        <Button type="primary" @click="save" :disabled="busy || !draft.text.trim()">{{ editingId ? '保存编辑' : thread ? '发送回复' : '发表评论' }}</Button>
      </Space>
    </Form>
    <template #footer><Button :disabled="busy" @click="emit('close', props.ownerId)">关闭</Button></template>
  </Modal>
</template>

<style scoped>
@media (hover: hover) {
  .sheet-thread__message:not(:hover, :focus-within) .sheet-thread__reply { opacity: 0; }
}
.sheet-thread__status { margin-block: 8px; }
.sheet-thread__messages { max-height: 34vh; overflow: auto; padding-inline-start: 1.4em; }
.sheet-thread__message + .sheet-thread__message { margin-block-start: 8px; }
.sheet-thread__text { margin-block: 4px 0; white-space: pre-wrap; overflow-wrap: anywhere; }
</style>
