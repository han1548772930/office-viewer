<script setup lang="ts">
import { ref, watch } from 'vue'
import { Alert, Form, FormItem, Input, Modal } from 'antdv-next'
const props = defineProps<{ open: boolean; value: string; error?: string; disabled?: boolean }>()
const emit = defineEmits<{ (event: 'update:value', value: string): void; (event: 'confirm'): void; (event: 'cancel'): void; (event: 'closed'): void }>()
const composing = ref(false)
watch(() => props.open, () => { composing.value = false })
function confirm() { if (!composing.value && !props.disabled) emit('confirm') }
</script>
<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="open" title="编辑形状文字" :keyboard="!composing" :focus-trigger-after-close="false" :mask-closable="false" :ok-button-props="{ disabled: composing || disabled }" @ok="confirm" @cancel="() => { if (!composing) emit('cancel') }">
    <Alert v-if="error" :message="error" type="error" show-icon />
    <Form :model="{ value }" layout="vertical" @finish="confirm">
      <FormItem label="文字"><Input.TextArea :value="value" :rows="8" :disabled="disabled" aria-label="形状文字" @update:value="emit('update:value', String($event ?? ''))" @compositionstart="composing = true" @compositionend="composing = false" @keydown.ctrl.enter.prevent="confirm" /></FormItem>
    </Form>
  </Modal>
</template>
