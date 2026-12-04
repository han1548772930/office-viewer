<script setup lang="ts">
import { Button, Form, FormItem, Modal, Radio, RadioGroup, theme } from 'antdv-next'
import { computed, ref, watch } from 'vue'
import { dataPanelAddress } from '../../features/sheet-sort-filter/sheet-data-panel-state.ts'
import type { SheetQuickSortRangeRequest } from './use-sheet-sort-filter.ts'

const props = defineProps<{ request: SheetQuickSortRangeRequest; editable: boolean }>()
const emit = defineEmits<{ choose: [choice: 'keep' | 'extend' | 'cancel'] }>()
const { token } = theme.useToken()
const choice = ref<'keep' | 'extend'>('extend'), composing = ref(false)
const disabled = computed(() => !props.editable || composing.value)
watch(() => props.request, request => { choice.value = request.canExtend ? 'extend' : 'keep'; composing.value = false }, { immediate: true })
function close(): void { if (!composing.value) emit('choose', 'cancel') }
function confirm(): void { if (!disabled.value && (choice.value !== 'extend' || props.request.canExtend)) emit('choose', choice.value) }
</script>

<template>
  <Modal open title="排序区域" :footer="null" :width="440" :keyboard="!composing" @cancel="close">
    <Form layout="vertical" :disabled="disabled" @submit.prevent="confirm" @compositionstart="composing = true" @compositionend="composing = false">
      <p>相邻单元格也包含数据。扩展选定区域可以让同一行的数据一起排序。</p>
      <FormItem label="排序区域选择" name="range-choice">
        <RadioGroup v-model:value="choice" aria-label="排序区域选择" :disabled="disabled">
          <Radio value="extend" :disabled="!request.canExtend">扩展选定区域（{{ dataPanelAddress(request.expandedRange) }}）</Radio>
          <Radio value="keep">仅对当前选区排序（{{ dataPanelAddress(request.sourceRange) }}）</Radio>
        </RadioGroup>
      </FormItem>
      <p v-if="request.extendDisabledReason" role="status" :style="{ color: token.colorTextSecondary }">{{ request.extendDisabledReason }}</p>
      <p v-if="!editable" role="status" :style="{ color: token.colorError }">数据、选区或权限已改变，请取消后重新执行排序。</p>
      <div class="quick-sort-actions"><Button :disabled="composing" @click="close">取消</Button><Button type="primary" html-type="submit" :disabled="disabled">{{ request.ascending ? '升序排序' : '降序排序' }}</Button></div>
    </Form>
  </Modal>
</template>

<style scoped>
.quick-sort-actions { display: flex; justify-content: flex-end; gap: 8px; }
:deep(.ant-radio-group) { display: flex; flex-direction: column; gap: 8px; }
</style>
