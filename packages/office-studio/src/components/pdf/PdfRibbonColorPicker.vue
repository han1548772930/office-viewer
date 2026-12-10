<script setup lang="ts">
import { computed, ref, shallowRef, watch } from 'vue'
import { Button, ColorPicker, Form, FormItem } from 'antdv-next'

const props = defineProps<{ value?: string; label: string; owner: unknown; getOwner: () => unknown; open?: boolean; disabled?: boolean; resetValue?: string; resetLabel?: string }>()
const emit = defineEmits<{ insert: [params: { value: string }]; close: [] }>()
const draft = ref(props.value ?? '#000000'), composing = ref(false)
const owner = shallowRef<unknown>()
watch(() => props.open, open => { if (open) { owner.value = props.owner; draft.value = props.value ?? '#000000' }; composing.value = false }, { immediate: true })
const unavailable = computed(() => props.disabled || composing.value || !props.open || props.owner !== owner.value || props.getOwner() !== owner.value)
function apply(): void {
  if (unavailable.value || !/^#[\da-f]{6}$/i.test(draft.value)) return
  emit('insert', { value: draft.value })
}
</script>

<template>
  <Form layout="vertical" @finish="apply" @compositionstart="composing = true" @compositionend="composing = false">
    <FormItem :label="label"><ColorPicker v-model:value="draft" value-format="hex" disabled-alpha show-text :aria-label="label" :disabled="unavailable" /></FormItem>
    <Button html-type="submit" type="primary" size="small" :disabled="unavailable">应用颜色</Button>
    <Button v-if="resetValue !== undefined" size="small" :disabled="unavailable" @click="!unavailable && emit('insert', { value: resetValue })">{{ resetLabel ?? '重置颜色' }}</Button>
  </Form>
</template>
