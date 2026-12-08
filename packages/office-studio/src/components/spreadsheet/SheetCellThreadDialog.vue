<script setup lang="ts">
import { computed, reactive, ref, watch } from 'vue'
import { Alert, Button, Form, FormItem, Modal, Popconfirm, Select, Space, Tag, TextArea } from 'antdv-next'
import { newSheetThreadId, retainSheetThreadMentions, SHEET_CELL_THREAD_TEXT_LIMIT, sheetThreadMessages,
  type SheetCellThread, type SheetCellThreadMention, type SheetCellThreadMessage, type SheetCellThreadPerson } from '../../domain/sheet-cell-threads'
import { canEditSheetThreadMessage, type SheetCellThreadChange } from '../../features/sheet-workbench/sheet-cell-thread-edit'

const props = defineProps<{ open: boolean; address?: string; thread?: SheetCellThread; editable: boolean; userId: string;
  anchors: string[]; people: SheetCellThreadPerson[]; error?: string }>()
const emit = defineEmits<{ close: []; closed: []; change: [change: SheetCellThreadChange]; select: [key: string] }>()
const draft = reactive<{ text: string; mentions: SheetCellThreadMention[] }>({ text: '', mentions: [] })
const editingId = ref<string>(), mentionPersonId = ref<string>()
const messages = computed(() => props.thread ? sheetThreadMessages(props.thread) : [])
const peopleOptions = computed(() => props.people.map(person => ({ value: person.id, label: person.displayName || person.userId || person.id })))
const composeLabel = computed(() => editingId.value ? '编辑评论' : props.thread ? '回复评论' : '评论内容')
const canWrite = computed(() => props.open && props.editable && !props.thread?.resolved)

function resetDraft(): void { editingId.value = undefined; draft.text = ''; draft.mentions = []; mentionPersonId.value = undefined }
watch(() => [props.open, props.address, props.thread, props.editable] as const, resetDraft, { flush: 'sync' })
function setText(value?: string | number): void {
  const text = String(value ?? '')
  draft.mentions = retainSheetThreadMentions(draft.text, text, draft.mentions) ?? []
  draft.text = text
}
function addMention(): void {
  if (!canWrite.value) return
  const option = peopleOptions.value.find(item => item.value === mentionPersonId.value)
  const person = option && props.people.find(item => item.id === option.value)
  if (!person || !option) return
  const label = `@${option.label}`, lead = draft.text && !/\s$/u.test(draft.text) ? ' ' : ''
  const start = draft.text.length + lead.length
  if (start + label.length + 1 > SHEET_CELL_THREAD_TEXT_LIMIT) return
  draft.text += `${lead}${label} `
  draft.mentions.push({ id: newSheetThreadId(), start, length: label.length, person })
  mentionPersonId.value = undefined
}
function beginEdit(message: SheetCellThreadMessage): void {
  if (!canWrite.value || !canEditSheetThreadMessage(message, props.userId)) return
  editingId.value = message.id; draft.text = message.text; draft.mentions = [...(message.mentions ?? [])]
}
function save(): void {
  if (!canWrite.value || !draft.text.trim() || draft.text.length > SHEET_CELL_THREAD_TEXT_LIMIT) return
  const content = { text: draft.text, mentions: [...draft.mentions] }
  emit('change', editingId.value ? { kind: 'edit', messageId: editingId.value, ...content }
    : { kind: props.thread ? 'reply' : 'create', ...content })
}
</script>

<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="open" :title="[thread ? '线程评论' : '新建评论', address].filter(Boolean).join(' · ')"
    :width="560" :mask="{ closable: false }" @cancel="emit('close')">
    <Alert v-if="error" :message="error" type="error" show-icon />
    <Form v-if="anchors.length > 1" layout="vertical">
      <FormItem label="合并区域中的评论">
        <Select :value="address" :options="anchors.map(key => ({ value: key, label: key }))" aria-label="评论锚点" @change="value => typeof value === 'string' && emit('select', value)" />
      </FormItem>
    </Form>
    <Space v-if="thread" class="sheet-thread__status" wrap>
      <Tag :color="thread.resolved ? 'default' : 'processing'">{{ thread.resolved ? '已解决' : '未解决' }}</Tag>
      <Button v-if="editable" size="small" @click="emit('change', { kind: 'resolve', resolved: !thread.resolved })">{{ thread.resolved ? '重新打开' : '解决评论' }}</Button>
    </Space>
    <ol v-if="messages.length" class="sheet-thread__messages" aria-label="评论消息">
      <li v-for="(message, index) in messages" :key="message.id" class="sheet-thread__message">
        <Space wrap>
          <strong>{{ message.author.displayName || message.author.userId || '未知作者' }}</strong>
          <time v-if="message.date" :datetime="message.date">{{ message.date }}</time>
          <Button v-if="canWrite && canEditSheetThreadMessage(message, userId)" size="small" type="link" @click="beginEdit(message)">编辑</Button>
          <Popconfirm v-if="editable" :title="index === 0 ? '删除整个线程及其回复？' : '删除这条回复？'" ok-text="删除" cancel-text="取消"
            @confirm="emit('change', { kind: 'remove', messageId: message.id })">
            <Button size="small" type="link" danger>删除</Button>
          </Popconfirm>
        </Space>
        <p class="sheet-thread__text">{{ message.text }}</p>
      </li>
    </ol>
    <Form v-if="canWrite" :model="draft" layout="vertical" @finish="save">
      <FormItem name="text" :label="composeLabel">
        <TextArea :value="draft.text" :aria-label="composeLabel" :rows="3" :maxlength="SHEET_CELL_THREAD_TEXT_LIMIT" @update:value="setText" />
      </FormItem>
      <FormItem v-if="peopleOptions.length" label="提及人员">
        <Space wrap>
          <Select v-model:value="mentionPersonId" :options="peopleOptions" placeholder="选择人员" style="min-width: 160px" />
          <Button :disabled="!mentionPersonId" @click="addMention">插入提及</Button>
        </Space>
      </FormItem>
      <Space>
        <Button v-if="editingId" @click="resetDraft">取消编辑</Button>
        <Button type="primary" html-type="submit" :disabled="!draft.text.trim()">{{ editingId ? '保存编辑' : thread ? '发送回复' : '发表评论' }}</Button>
      </Space>
    </Form>
    <template #footer><Button @click="emit('close')">关闭</Button></template>
  </Modal>
</template>

<style scoped>
.sheet-thread__status { margin-block: 8px; }
.sheet-thread__messages { max-height: 34vh; overflow: auto; padding-inline-start: 1.4em; }
.sheet-thread__message + .sheet-thread__message { margin-block-start: 8px; }
.sheet-thread__text { margin-block: 4px 0; white-space: pre-wrap; overflow-wrap: anywhere; }
</style>
