<script setup lang="ts">
import { Alert, Avatar, Button, Empty, Form, FormItem, Input, Listy, Space, theme } from 'antdv-next'
import { computed, nextTick, onBeforeUnmount, ref, watch } from 'vue'
import type { OfficeServerPlugin } from '../office-server-plugin'
import type { OfficeStudio } from '../../../api/office-studio.ts'
import type { OfficeChatSession, OfficeChatState } from '../office-chat-session'
import { officePresenceColor } from '../office-presence-style'

const props = defineProps<{ plugin?: OfficeServerPlugin; studio?: OfficeStudio; connect?: () => OfficeChatSession | undefined;
  chatState?: OfficeChatState; canChat?: boolean; unitId: string; locale: string; visible?: boolean }>()
const { token } = theme.useToken()
const draft = ref(''), localError = ref(''), composing = ref(false)
const messagesHost = ref<HTMLElement>(), following = ref(true)
const state = computed(() => props.plugin?.state.chat[props.unitId] ?? props.chatState)
const messages = computed(() => [...(state.value?.messages ?? [])])
const isVisible = () => props.visible !== false
const clock = computed(() => new Intl.DateTimeFormat(props.locale, { dateStyle: 'short', timeStyle: 'short' }))
const disabled = computed(() => {
  const policy = props.plugin?.policy(props.unitId)
  const allowed = props.plugin ? policy?.capabilities.view && policy.capabilities.chat : props.canChat
  return !allowed || state.value?.sending === true
})
function execute(id: string, params: Record<string, unknown> = {}): Promise<unknown> {
  const studio = props.plugin?.studio ?? props.studio
  return studio?.executeCommand(id, { unitId: props.unitId, ...params }) ?? Promise.resolve(false)
}
let session: OfficeChatSession | undefined, generation = 0
watch(() => [props.plugin, props.unitId] as const, () => {
  generation++; session = undefined; draft.value = ''; localError.value = ''
  following.value = true
  try { session = props.plugin?.chat(props.unitId) ?? props.connect?.(); void session?.refresh().catch(() => {}) }
  catch (error) { localError.value = error instanceof Error ? error.message : '聊天连接不可用。' }
}, { immediate: true })
async function send(): Promise<void> {
  if (!session || disabled.value || composing.value) return
  const owner = session, version = generation, text = state.value?.pendingText ?? draft.value
  if (!text.trim()) return
  localError.value = ''
  following.value = true
  try {
    const sent = await execute('office.operation.send-chat', { text })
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
function loadEarlier(): void { following.value = false; void execute('office.operation.chat-earlier').catch(error => { localError.value = String(error) }) }
function refresh(): void { following.value = true; void execute('office.operation.refresh-chat').catch(error => { localError.value = String(error) }) }
function markVisibleRead(): void {
  if (!isVisible() || !following.value || !messagesHost.value?.clientHeight) return
  const sequence = state.value?.messages.at(-1)?.sequence
  if (sequence === undefined || !state.value?.unreadCount) return
  void execute('office.operation.mark-chat-read', { sequence }).catch(() => {})
}
function scrolled(): void {
  const host = messagesHost.value; if (!host) return
  following.value = host.scrollHeight - host.clientHeight - host.scrollTop <= 16
  markVisibleRead()
}
watch(() => [state.value?.messages, state.value?.unreadCount, props.visible] as const, async () => {
  const host = messagesHost.value, version = generation
  if (!host || !isVisible()) return
  const top = host.getBoundingClientRect().top
  const anchor = [...host.querySelectorAll<HTMLElement>('[data-chat-sequence]')].find(element => element.getBoundingClientRect().bottom > top)
  const sequence = anchor?.dataset.chatSequence, offset = anchor ? anchor.getBoundingClientRect().top - top : 0
  await nextTick()
  if (version !== generation || host !== messagesHost.value || !isVisible()) return
  if (following.value) { host.scrollTop = host.scrollHeight; markVisibleRead() }
  else if (sequence) {
    const replacement = host.querySelector<HTMLElement>(`[data-chat-sequence="${sequence}"]`)
    if (replacement) host.scrollTop += replacement.getBoundingClientRect().top - host.getBoundingClientRect().top - offset
  }
})
onBeforeUnmount(() => { generation++; session = undefined })
</script>

<template>
  <section aria-label="协作聊天" :style="{ color: token.colorText }">
    <Space wrap>
      <Button size="small" :loading="state?.loading" :disabled="!state?.hasEarlier" @click="loadEarlier">更早的消息</Button>
      <Button size="small" :loading="state?.loading" @click="refresh">最新消息</Button>
      <Button v-if="state?.unreadCount" size="small" @click="refresh">{{ state.unreadCount }} 条未读消息</Button>
    </Space>
    <Alert v-if="localError || state?.error" type="error" show-icon :message="localError || state?.error" />
    <div ref="messagesHost" class="office-chat-messages" role="log" aria-label="聊天消息" :aria-live="visible === false ? 'off' : 'polite'" aria-relevant="additions" :aria-busy="state?.loading" @scroll="scrolled">
      <Empty v-if="!state?.messages.length" description="暂无聊天消息" />
      <Listy v-else :items="messages" row-key="sequence" :row-hoverable="false">
        <template #itemRender="item">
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
