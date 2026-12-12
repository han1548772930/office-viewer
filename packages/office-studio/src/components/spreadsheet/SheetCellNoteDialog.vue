<script setup lang="ts">
import { computed, onBeforeUnmount, onDeactivated, onMounted, reactive, ref, watch } from 'vue'
import { Alert, Button, Form, FormItem, Input, Modal, Select, Space, Switch, theme } from 'antdv-next'
import { SHEET_CELL_NOTE_TEXT_LIMIT, type SheetCellNote } from '../../domain/sheet-cell-notes'
import type { SheetCellNoteChange } from '../../api/sheet-cell-note-commands'
import type { RenderRect } from '../../rendering/contracts'
import { useSheetMenuComposition } from './use-sheet-menu-composition'

// The workbench keys this component by editor id. A commit updates the baseline
// and history target without remounting the input or disturbing its selection.
const props = defineProps<{
  owner: number; address: string; placement?: { host: HTMLElement; rect: RenderRect; resize: (width: number, height: number) => SheetCellNote['anchor'] }; note?: SheetCellNote
  editable: boolean; anchors: string[]; error?: string; placeholder: string; saveLocked?: boolean; removeLocked?: boolean
  apply: (id: number, change?: SheetCellNoteChange, keepOpen?: boolean) => boolean
}>()
const emit = defineEmits<{ close: [owner: number, restoreFocus: boolean]; select: [owner: number, key: string] }>()
const owner = props.owner, { token } = theme.useToken()
const draft = reactive<{ text: string; visible: boolean; anchor?: SheetCellNote['anchor'] }>({ text: props.note?.text ?? '', visible: !!props.note?.visible })
const resized = ref<{ width: number; height: number }>()
const details = ref(!props.placement || props.anchors.length > 1)
const inline = computed(() => !details.value && props.placement ? props.placement : undefined)
const style = computed(() => {
  const rect = inline.value?.rect
  if (!rect || !inline.value) return
  const { width, height } = resized.value ?? rect, host = inline.value.host
  const left = getComputedStyle(host).direction === 'rtl' ? rect.x + rect.width - width : rect.x
  return { left: `${Math.max(0, Math.min(left, host.clientWidth - width))}px`, top: `${Math.max(0, Math.min(rect.y, host.clientHeight - height))}px`,
    width: `${width}px`, height: `${height}px` }
})
const field = ref<HTMLElement>(), popup = ref<HTMLElement>()
const input = useSheetMenuComposition(), { composing } = input
const pending = ref(false), closed = ref(false)
const busy = computed(() => closed.value || pending.value || composing.value)
const writable = computed(() => props.editable && !props.saveLocked)
const valid = computed(() => draft.text.length <= SHEET_CELL_NOTE_TEXT_LIMIT || draft.text === props.note?.text)
const dirty = computed(() => !props.note || draft.text !== props.note.text || draft.visible !== props.note.visible
  || !!draft.anchor && draft.anchor.join() !== props.note.anchor?.join())
let timer: ReturnType<typeof setTimeout> | undefined, frame: number | undefined
function cancelTimer() {
  if (timer !== undefined) clearTimeout(timer)
  timer = undefined
}
function cancelFrame() {
  if (frame !== undefined) cancelAnimationFrame(frame)
  frame = undefined
}
function close(restoreFocus: boolean) {
  if (closed.value) return
  closed.value = true
  cancelTimer(); cancelFrame()
  emit('close', owner, restoreFocus)
}
function send(change: SheetCellNoteChange | undefined, keepOpen: boolean) {
  if (busy.value || !props.editable || (change ? !writable.value || !valid.value : !props.note || props.removeLocked)) return false
  if (change && !props.note && !change.anchor && inline.value) {
    const { width, height } = inline.value.rect
    change.anchor = inline.value.resize(width, height)
  }
  cancelTimer()
  pending.value = true
  try {
    const saved = props.apply(owner, change, keepOpen)
    if (saved && !keepOpen) closed.value = true
    return saved
  } finally { pending.value = false }
}
function resetSize() {
  resized.value = undefined
  delete draft.anchor
  const area = field.value?.querySelector('textarea')
  if (area) { area.style.removeProperty('width'); area.style.removeProperty('height') }
}
function schedule() {
  cancelTimer()
  if (!inline.value || !writable.value || busy.value || !valid.value || !dirty.value) return
  timer = setTimeout(() => {
    timer = undefined
    if (!inline.value || !dirty.value || busy.value || !writable.value || !valid.value) return
    if (send({ ...draft }, true)) return
    if (!props.note) { close(false); return }
    draft.text = props.note.text
    draft.visible = props.note.visible
    resetSize()
    // The synchronous text watcher may have seen a rejected resize as dirty.
    cancelTimer()
  }, 300)
}
function keydown(event: KeyboardEvent) {
  if (input.blocked(event)) { event.stopPropagation(); return }
  if (event.key === 'Escape') {
    event.preventDefault(); event.stopPropagation(); close(true)
  } else if (event.key === 'Enter' && (event.ctrlKey || event.metaKey)) {
    event.preventDefault(); event.stopPropagation(); send({ ...draft }, false)
  }
}
function outside(event: Event) {
  if (!inline.value || closed.value || !popup.value || event.composedPath().includes(popup.value)) return
  // Never leave a timer pointing at the previous cell after a pointer gesture.
  cancelTimer()
  if (busy.value) {
    // An outside pointerdown precedes blur/compositionend. Keep the focus
    // until IME has supplied the final input and the same-task latch clears.
    event.preventDefault()
    event.stopPropagation()
    return
  }
  if (writable.value && dirty.value && (props.note || draft.text)) {
    if (!send({ ...draft }, true)) {
      event.preventDefault()
      event.stopPropagation()
      details.value = true
      return
    }
  }
  close(false)
}
function focus() {
  cancelFrame()
  if (!writable.value || closed.value) return
  frame = requestAnimationFrame(() => {
    frame = undefined
    const area = field.value?.querySelector('textarea')
    if (!area?.isConnected || !writable.value || busy.value) return
    area.focus({ preventScroll: true })
    area.setSelectionRange(area.value.length, area.value.length)
  })
}
watch(() => props.placement, position => {
  if (!position) details.value = true
}, { flush: 'sync' })
watch(details, () => { cancelTimer(); cancelFrame(); input.reset() }, { flush: 'sync' })
watch(writable, allowed => {
  if (allowed) return
  cancelTimer(); cancelFrame(); input.reset()
  draft.text = props.note?.text ?? ''
  draft.visible = !!props.note?.visible
  resetSize()
}, { flush: 'sync' })
watch([() => draft.text, composing], schedule, { flush: 'sync' })
watch(field, (host, _, cleanup) => {
  focus()
  const area = host?.querySelector('textarea')
  if (!area || !inline.value || typeof ResizeObserver === 'undefined') return
  const observer = new ResizeObserver(() => {
    const placement = inline.value
    if (!placement || closed.value || !writable.value || !area.isConnected || !host?.contains(area)) return
    // Native resize writes inline dimensions. Layout, theme and zoom changes
    // alone must never manufacture an edit or overwrite an imported anchor.
    if (!area.style.width && !area.style.height) return
    const width = area.offsetWidth, height = area.offsetHeight, prior = resized.value ?? placement.rect
    if (!width || !height || width === prior.width && height === prior.height) return
    const anchor = placement.resize(width, height)
    if (!anchor) return
    resized.value = { width, height }
    draft.anchor = anchor
    schedule()
  })
  observer.observe(area)
  cleanup(() => observer.disconnect())
}, { flush: 'post' })
onMounted(() => {
  document.addEventListener('pointerdown', outside, true)
  document.addEventListener('contextmenu', outside, true)
  focus(); schedule()
})
function dispose() {
  closed.value = true
  cancelTimer(); cancelFrame()
  document.removeEventListener('pointerdown', outside, true)
  document.removeEventListener('contextmenu', outside, true)
}
onBeforeUnmount(dispose)
onDeactivated(dispose)
</script>

<template>
  <Teleport v-if="inline" :to="inline.host">
    <div ref="popup" class="cell-note-editor" :class="{ writable }" :style="style" :data-sheet-note="address" :title="note?.author || undefined"
      @pointerdown.stop @pointermove.stop @pointerup.stop @pointercancel.stop @click.stop @dblclick.stop @contextmenu.stop
      @keydown.stop="keydown" @keyup.stop @copy.stop @cut.stop @paste.stop @compositionstart.capture="input.start" @compositionend.capture="input.end">
      <Form :model="draft" @submit.prevent>
        <div ref="field" class="cell-note-field">
          <FormItem name="text" no-style>
            <Input.TextArea v-model:value="draft.text" aria-label="批注" :placeholder="writable ? placeholder : undefined"
              :read-only="!writable" :maxlength="Math.max(SHEET_CELL_NOTE_TEXT_LIMIT, note?.text.length ?? 0)" />
          </FormItem>
        </div>
        <Button class="cell-note-details" size="small" type="text" aria-label="批注选项" :disabled="busy" @click="details = true">…</Button>
        <Alert v-if="error" :message="error" type="error" show-icon />
      </Form>
    </div>
  </Teleport>
  <Modal v-else :open="true" :keyboard="!busy" :focusable="{ focusTriggerAfterClose: false }"
    :title="[note ? (editable ? '编辑批注' : '查看批注') : '添加批注', address].join(' · ')" :width="480" @cancel="!busy && close(true)">
    <Alert v-if="error" :message="error" type="error" show-icon />
    <Form :model="draft" layout="vertical" @submit.prevent>
      <FormItem v-if="anchors.length > 1" label="合并区域中的批注">
        <Select :disabled="busy" :value="address" :options="anchors.map(key => ({ value: key, label: key }))" aria-label="批注锚点"
          @change="value => !busy && typeof value === 'string' && emit('select', owner, value)" />
      </FormItem>
      <FormItem v-if="note?.author" label="作者">{{ note.author }}</FormItem>
      <div ref="field" @compositionstart.capture="input.start" @compositionend.capture="input.end" @keydown="keydown">
        <FormItem name="text" label="批注">
          <Input.TextArea aria-label="批注" v-model:value="draft.text" :placeholder="writable ? placeholder : undefined" :read-only="!writable" :rows="6" :maxlength="Math.max(SHEET_CELL_NOTE_TEXT_LIMIT, note?.text.length ?? 0)" />
        </FormItem>
      </div>
      <FormItem name="visible" label="始终显示在工作表上">
        <Switch v-model:checked="draft.visible" :disabled="busy || !writable" />
      </FormItem>
    </Form>
    <template #footer>
      <Space>
        <Button v-if="note && editable" :disabled="busy || removeLocked" danger @click="send(undefined, false)">删除批注</Button>
        <Button :disabled="busy" @click="close(true)">{{ editable ? '取消' : '关闭' }}</Button>
        <Button v-if="editable" type="primary" :disabled="busy || !writable || !valid" @click="send({ ...draft }, false)">保存</Button>
      </Space>
    </template>
  </Modal>
</template>

<style scoped>
.cell-note-editor { position: absolute; z-index: 4; user-select: text; touch-action: auto; box-sizing: border-box; }
.cell-note-editor :deep(form), .cell-note-field, .cell-note-field :deep(textarea) { display: block; width: 100%; height: 100%; }
.cell-note-field :deep(textarea) { resize: none; padding-inline-end: 26px; overflow: auto; overscroll-behavior: contain;
  background: v-bind('token.colorBgContainer'); color: v-bind('token.colorText'); box-shadow: v-bind('token.boxShadowSecondary'); }
.cell-note-editor.writable .cell-note-field :deep(textarea) { resize: both; min-width: 4px; min-height: 4px; max-width: none; }
.cell-note-details { position: absolute; inset-inline-end: 2px; top: 2px; }
</style>
