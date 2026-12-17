<script setup lang="ts">
import { computed, nextTick, onMounted, useId, watch } from 'vue'
import { Alert, Button, Form, FormItem, Input, Modal } from 'antdv-next'
import { Plus, Trash2 } from 'lucide-vue-next'
import { SparklineRangeField, sparklineRangeRowsText, type SparklineRangeRows } from '../../features/sparkline/sheet-sparkline-range-pick.ts'
import { useSheetDialogDrag } from './use-sheet-dialog-drag.ts'

const props = defineProps<{ state: SparklineRangeRows; composing: boolean }>()
const emit = defineEmits<{ update: [state: SparklineRangeRows]; composition: [value: boolean]; finish: [value?: string] }>()
const id = 'sparkline-range-' + useId()
const title = computed(() => props.state.field === SparklineRangeField.Source ? '选择源数据区域' : '选择放置区域')
const { startDrag, renderDialog } = useSheetDialogDrag(() => !props.composing)
const validation = computed(() => {
  try { return { value: sparklineRangeRowsText(props.state) } }
  catch (error) { return { error: error instanceof Error ? error.message : String(error) } }
})
function focusRow() {
  const input = document.getElementById(`${id}-${props.state.active}`)
  input?.focus({ preventScroll: true }); input?.scrollIntoView({ block: 'nearest' })
}
onMounted(() => void nextTick(focusRow))
watch(() => props.state.active, focusRow, { flush: 'post' })
function edit(index: number, text: string) {
  const rows = [...props.state.rows]; rows[index] = text
  emit('update', { ...props.state, rows, active: index })
}
function activate(index: number) {
  if (index !== props.state.active && !props.composing) emit('update', { ...props.state, active: index })
}
function changeLength(remove?: number) {
  if (props.composing || props.state.item) return
  const rows = [...props.state.rows]
  if (remove === undefined) rows.push('')
  else if (rows.length > 1) rows.splice(remove, 1)
  emit('update', { ...props.state, rows, active: Math.min(remove ?? rows.length - 1, rows.length - 1) })
  void nextTick(focusRow)
}
function cancel() { if (!props.composing) emit('finish') }
function accept() { if (!props.composing && validation.value.value) emit('finish', validation.value.value) }
function escape(event: KeyboardEvent) {
  event.stopPropagation()
  if (!event.isComposing && !props.composing) { event.preventDefault(); cancel() }
}
</script>

<template>
  <Modal open :width="328" :footer="null" :mask="false" :keyboard="false" :scroll-lock="false" :closable="{ disabled: composing }"
    :modal-render="renderDialog" :focusable="{ trap: false, focusTriggerAfterClose: false }" :after-open-change="shown => { if (shown) focusRow() }"
    :styles="{ wrapper: { pointerEvents: 'none' }, container: { pointerEvents: 'auto' } }" @cancel="cancel" @keydown.esc="escape">
    <template #title><span class="range-title" @pointerdown="startDrag">{{ title }}</span></template>
    <Form layout="vertical" :model="state" data-testid="sparkline-range-dialog" @keydown.esc="escape" @submit.prevent="accept"
      @compositionstart.capture="emit('composition', true)" @compositionend.capture="emit('composition', false)">
      <div class="range-rows">
        <div v-for="(text, index) in state.rows" :key="index" class="range-row">
          <FormItem :name="['rows', index]" :style="{ marginBottom: 0, flex: 1, minWidth: 0 }">
            <Input :id="`${id}-${index}`" :value="text" :aria-label="`${title} ${index + 1}`" :disabled="composing && index !== state.active"
              @focus="activate(index)" @update:value="value => edit(index, String(value))" />
          </FormItem>
          <Button v-if="state.rows.length > 1" type="text" :aria-label="`删除区域 ${index + 1}`" :disabled="composing" @click="changeLength(index)"><Trash2 :size="16" /></Button>
        </div>
      </div>
      <Button v-if="!state.item" type="link" :disabled="composing" @click="changeLength()"><Plus :size="16" />添加区域</Button>
      <Alert v-if="validation.error && !composing" type="error" :title="validation.error" show-icon />
      <div class="range-actions"><Button :disabled="composing" @click="cancel">取消</Button>
        <Button type="primary" :disabled="composing || !validation.value" @click="accept">确定</Button></div>
    </Form>
  </Modal>
</template>

<style scoped>
.range-title { display: block; cursor: move; touch-action: none; user-select: none; }
.range-rows { display: grid; gap: 4px; max-height: 240px; overflow-y: auto; }
.range-row { display: flex; align-items: center; min-height: 40px; gap: 4px; }
.range-actions { display: flex; justify-content: flex-end; gap: 8px; margin-top: 16px; }
</style>
