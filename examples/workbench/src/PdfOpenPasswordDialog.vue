<script setup lang="ts">
import { Form, FormItem, Input, Modal } from 'antdv-next'
import { computed, nextTick, ref, useId, watch } from 'vue'

const props = defineProps<{ request?: { readonly name: string; readonly incorrect: boolean } }>()
const emit = defineEmits<{ submit: [password: string]; cancel: []; closed: [] }>()
const password = ref('')
const input = ref<InstanceType<typeof Input.Password>>()
const id = useId()
const valid = computed(() => !/[\u0000\ud800-\udfff]/u.test(password.value) && new TextEncoder().encode(password.value).length <= 127)
watch(() => props.request, async request => {
  password.value = ''
  if (!request) return
  await nextTick()
  const root = input.value?.$el as HTMLElement | undefined
  if (props.request === request) root?.querySelector<HTMLInputElement>('input')?.focus()
}, { flush: 'post' })

function submit(): void {
  if (!props.request || !valid.value) return
  const value = password.value
  password.value = ''
  emit('submit', value)
}
</script>

<template>
  <Modal
    :open="Boolean(request)" title="打开受保护的 PDF" ok-text="打开文件" cancel-text="取消打开"
    :ok-button-props="{ disabled: !valid }" :closable="{ afterClose: () => emit('closed') }"
    @ok="submit" @cancel="emit('cancel')"
  >
    <Form layout="vertical" @finish="submit">
      <FormItem
        :html-for="id" :label="request?.name" :validate-status="!valid || request?.incorrect ? 'error' : undefined"
        :help="!valid ? '密码最多使用 127 个 UTF-8 字节。' : request?.incorrect ? '密码不正确，请重试。' : undefined"
      >
        <Input.Password :id="id" ref="input" v-model:value="password" aria-label="PDF 打开密码" autocomplete="off" @press-enter="submit" />
      </FormItem>
    </Form>
  </Modal>
</template>
