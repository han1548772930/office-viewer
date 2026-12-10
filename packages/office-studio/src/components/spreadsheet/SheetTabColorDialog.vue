<script setup lang="ts">
import { ref, watch } from 'vue'
import { ColorPicker, Form, FormItem, Modal } from 'antdv-next'

const props = defineProps<{ requestId: number; request: { sheetId: string; name: string; color?: string } | null }>()
const emit = defineEmits<{
  (event: 'confirm', color: string, requestId: number): void
  (event: 'cancel', requestId: number): void
  (event: 'closed', requestId: number): void
}>()
const requestId = props.requestId
const color = ref<string | undefined>()
watch(() => props.request, request => { color.value = request?.color ?? '#000000' }, { immediate: true })
function confirm() { if (props.request) emit('confirm', color.value ?? '', requestId) }
</script>

<template>
  <Modal :closable="{ afterClose: () => emit('closed', requestId) }" :open="Boolean(request)" :title="`标签颜色 · ${request?.name ?? ''}`" ok-text="确定" cancel-text="取消" :width="360" :focusable="{ focusTriggerAfterClose: false }" @ok="confirm" @cancel="emit('cancel', requestId)" >
    <Form layout="vertical" :model="{ color }" @finish="confirm">
      <FormItem label="标签颜色" name="color">
        <ColorPicker v-model:value="color" value-format="hex" :disabled-alpha="true" allow-clear show-text aria-label="工作表标签颜色" />
      </FormItem>
    </Form>
  </Modal>
</template>
