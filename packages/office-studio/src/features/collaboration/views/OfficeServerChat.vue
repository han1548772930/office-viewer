<script setup lang="ts">
import { Alert, Avatar, Button, Empty, Form, FormItem, Input, Listy, Space, theme } from 'antdv-next'
import { computed, onBeforeUnmount, ref, watch } from 'vue'
import type { OfficeServerPlugin } from '../office-server-plugin'
import type { OfficeChatSession } from '../office-chat-session'
import { officePresenceColor } from '../office-presence-style'

const props = defineProps<{ plugin: OfficeServerPlugin; unitId: string; locale: string }>()
const { token } = theme.useToken()
const draft = ref(''), localError = ref(''), composing = ref(false)
const state = computed(() => props.plugin.state.chat[props.unitId])
const clock = computed(() => new Intl.DateTimeFormat(props.locale, { dateStyle: 'short', timeStyle: 'short' }))
const disabled = computed(() => !props.plugin.policy(props.unitId)?.capabilities.view || !props.plugin.policy(props.unitId)?.capabilities.chat || state.value?.sending === true)
let session: OfficeChatSession | undefined, generation = 0
watch(() => [props.plugin, props.unitId] as const, () => {
  generation++; session = undefined; draft.value = ''; localError.value = ''
  try { session = props.plugin.chat(props.unitId); void session.refresh().catch(() => {}) }
  catch (error) { localError.value = error instanceof Error ? error.message : '聊天连接不可用。' }
}, { immediate: true })
async function send(): Promise<void> {
  if (!session || disabled.value || composing.value) return
  const owner = session, version = generation, text = state.value?.pendingText ?? draft.value
  if (!text.trim()) return
  localError.value = ''
  try {
    const sent = await props.plugin.studio.executeCommand('office.operation.send-chat', { unitId: props.unitId, text })
    if (sent !== true) return
    if (owner === session && version === generation && draft.value === text) draft.value = ''
  } catch (error) {
    if (owner === session && version === generation) localError.value = error instanceof Error ? error.message : '消息发送失败。'
  }
}
function keydown(event: KeyboardEvent): void {
  if (event.key === 'Enter' && !event.shiftKey && !event.isComposing && !composing.value) {
    event.preventDefault(); void send()
  }
}
function loadEarlier(): void { void props.plugin.studio.executeCommand('office.operation.chat-earlier', { unitId: props.unitId }).catch(error => { localError.value = String(error) }) }
function refresh(): void { void props.plugin.studio.executeCommand('office.operation.refresh-chat', { unitId: props.unitId }).catch(error => { localError.value = String(error) }) }
onBeforeUnmount(() => { generation++; session = undefined })
</script>

<template>
  <section aria-label="协作聊天" :style="{ color: token.colorText }">
    <Space wrap>
      <Button size="small" :loading="state?.loading" :disabled="!state?.hasEarlier" @click="loadEarlier">更早的消息</Button>
      <Button size="small" :loading="state?.loading" @click="refresh">最新消息</Button>
    </Space>
    <Alert v-if="localError || state?.error" type="error" show-icon :message="localError || state?.error" />
    <div class="office-chat-messages" role="log" aria-label="聊天消息" aria-live="polite" aria-relevant="additions" :aria-busy="state?.loading">
      <Empty v-if="!state?.messages.length" description="暂无聊天消息" />
      <Listy v-else :data-source="state.messages" item-key="sequence">
        <template #item="{ item }">
          <div class="office-chat-message" :data-chat-sequence="item.sequence">
            <Space>
              <Avatar :size="24" :style="{ backgroundColor: officePresenceColor(item.userId) }">{{ Array.from(item.displayName)[0] }}</Avatar>
              <span>{{ item.displayName }}</span>
              <time :datetime="new Date(item.timestamp).toISOString()" :style="{ color: token.colorTextSecondary }">{{ clock.format(item.timestamp) }}</time>
            </Space>
            <p :style="{ backgroundColor: token.colorFillTertiary, borderRadius: `${token.borderRadius}px` }">{{ item.text }}</p>
          </div>
        </template>
      </Listy>
    </div>
    <Form layout="vertical" @finish="send">
      <FormItem label="发送消息">
        <Input.TextArea v-model:value="draft" :maxlength="32768" :auto-size="{ minRows: 2, maxRows: 6 }"
          :disabled="disabled || state?.pendingText !== undefined" placeholder="Enter 发送，Shift+Enter 换行"
          @keydown="keydown" @compositionstart="composing = true" @compositionend="composing = false" />
      </FormItem>
      <Button type="primary" html-type="submit" :loading="state?.sending" :disabled="disabled || composing || !(state?.pendingText ?? draft).trim()">
        {{ state?.pendingText !== undefined ? '重试发送' : '发送' }}
      </Button>
    </Form>
  </section>
</template>

<style scoped>
.office-chat-messages { max-height: 360px; overflow: auto; margin: 12px 0; }
.office-chat-message { width: 100%; min-width: 0; padding: 8px 0; }
.office-chat-message p { margin: 6px 0 0; padding: 8px 10px; white-space: pre-wrap; overflow-wrap: anywhere; }
.office-chat-message time { font-size: 11px; }
</style>
