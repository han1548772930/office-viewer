import type { OfficeServerClient } from './office-server-client.ts'
import { OfficeServerError } from './office-server-protocol.ts'
import { assertOfficeChatWrite, type OfficeChatMessage, type OfficeChatPage, type OfficeChatWrite } from './office-chat-protocol.ts'

export interface OfficeChatState {
  messages: readonly OfficeChatMessage[]; loading: boolean; sending: boolean; hasEarlier: boolean; hasMore: boolean
  error: string; pendingText?: string; unreadCount: number
}
/** One authenticated unit owns its cursor, pending retry, and requests. Server
 * sequence is independent from Office content history and presence leases. */
export class OfficeChatSession {
  private state: OfficeChatState = { messages: [], loading: false, sending: false, hasEarlier: false, hasMore: false, error: '', unreadCount: 0 }
  private receivedSequence?: number
  private readonly unread = new Set<number>()
  private readonly abort = new AbortController()
  private disposed = false
  private cursor?: number
  private pending?: OfficeChatWrite
  private loading?: Promise<void>
  private refreshAgain = false
  private readonly client: Pick<OfficeServerClient, 'chat' | 'sendChat'>
  readonly unitId: string
  private readonly userId: string
  private readonly assertCurrent: () => void
  private readonly changed: (state: OfficeChatState) => void
  constructor(client: Pick<OfficeServerClient, 'chat' | 'sendChat'>, unitId: string,
    userId: string, assertCurrent: () => void, changed: (state: OfficeChatState) => void) {
    this.client = client
    this.unitId = unitId
    this.userId = userId
    this.assertCurrent = assertCurrent
    this.changed = changed
  }
  private current(): void {
    if (this.disposed) throw new OfficeServerError('CHAT_CLOSED', '聊天连接已关闭。')
    this.assertCurrent()
  }
  private publish(patch: Partial<OfficeChatState>): void {
    if (this.disposed) return
    this.state = { ...this.state, ...patch }; this.changed(this.state)
  }
  private fail(error: unknown): void {
    if (this.disposed) return
    if (error instanceof OfficeServerError && (error.status === 401 || error.status === 403)) {
      this.pending = undefined; this.cursor = undefined
      this.unread.clear(); this.receivedSequence = undefined
      this.publish({ messages: [], hasEarlier: false, hasMore: false, pendingText: undefined, unreadCount: 0 })
    }
    this.publish({ error: error instanceof Error ? error.message : '聊天请求失败。' })
  }
  private merge(page: OfficeChatPage, earlier = false): void {
    this.current()
    const messages = new Map(this.state.messages.map(message => [message.sequence, message]))
    for (const message of page.messages) {
      const old = messages.get(message.sequence)
      if (old && JSON.stringify(old) !== JSON.stringify(message)) throw new OfficeServerError('PROTOCOL_INVALID', '已确认的聊天消息发生变化。')
      messages.set(message.sequence, message)
    }
    const sorted = [...messages.values()].sort((a, b) => a.sequence - b.sequence)
    const bounded = earlier ? sorted.slice(0, 1000) : sorted.slice(-1000)
    this.publish({ messages: bounded, hasEarlier: (bounded[0]?.sequence ?? 1) > 1 })
  }
  refresh(): Promise<void> {
    if (this.loading) { this.refreshAgain = true; return this.loading }
    return this.load(false)
  }
  loadEarlier(): Promise<void> { return this.loading ?? this.load(true) }
  latest(): Promise<void> {
    if (this.loading) return this.loading
    this.current(); this.cursor = undefined
    this.publish({ messages: [], hasEarlier: false, hasMore: false })
    return this.refresh()
  }
  private load(earlier: boolean): Promise<void> {
    const task = Promise.resolve().then(async () => {
      this.current(); this.publish({ loading: true, error: '' })
      let after = earlier ? Math.max(0, (this.state.messages[0]?.sequence ?? 1) - 101) : this.cursor
      for (let batch = 0; batch < (earlier ? 1 : 10); batch++) {
        const page = await this.client.chat(this.unitId, after, { signal: this.abort.signal }); this.current()
        if (after !== undefined && page.messages.length && page.messages[0]!.sequence !== after + 1)
          throw new OfficeServerError('PROTOCOL_INVALID', '聊天增量缺少连续消息。')
        this.merge(page, earlier)
        if (!earlier) {
          if (this.receivedSequence !== undefined) for (const message of page.messages) {
            if (message.sequence > this.receivedSequence && message.userId !== this.userId) this.unread.add(message.sequence)
          }
          this.receivedSequence = Math.max(this.receivedSequence ?? 0, page.nextSequence)
          this.cursor = page.nextSequence; this.publish({ hasMore: page.hasMore, unreadCount: this.unread.size })
          after = page.nextSequence
        }
        if (!page.hasMore) break
      }
    }).catch(error => { this.fail(error); throw error }).finally(() => {
      if (this.loading === task) this.loading = undefined
      this.publish({ loading: false })
      if (this.refreshAgain && !this.disposed) {
        this.refreshAgain = false; void this.refresh().catch(() => {})
      }
    })
    this.loading = task
    return task
  }
  /** A failed or ambiguous send retains the exact ID until acknowledged. */
  markRead(throughSequence: number): void {
    this.current()
    if (!Number.isSafeInteger(throughSequence) || throughSequence < 0 || throughSequence > (this.state.messages.at(-1)?.sequence ?? 0)) throw new RangeError('已读位置不属于当前聊天消息。')
    for (const sequence of this.unread) if (sequence <= throughSequence) this.unread.delete(sequence)
    if (this.state.unreadCount !== this.unread.size) this.publish({ unreadCount: this.unread.size })
  }
  async send(text: string): Promise<void> {
    this.current()
    if (this.state.sending) throw new OfficeServerError('CHAT_BUSY', '消息正在发送。')
    if (this.pending && this.pending.text !== text) throw new OfficeServerError('CHAT_UNCONFIRMED', '上一条消息尚未确认，请先重试原消息。')
    const request = this.pending ?? { requestId: crypto.randomUUID(), text }
    assertOfficeChatWrite(request); this.pending = request
    this.publish({ sending: true, pendingText: request.text, error: '' })
    try {
      const page = await this.client.sendChat(this.unitId, request, { signal: this.abort.signal }); this.current()
      if (page.messages.some(message => message.userId !== this.userId)) throw new OfficeServerError('PROTOCOL_INVALID', '消息确认的作者不匹配。')
      this.merge(page)
      this.pending = undefined; this.publish({ pendingText: undefined })
      // The acknowledgement can skip other authors' concurrent messages. Only
      // the incremental read may advance the receive cursor.
      await this.refresh().catch(() => {})
    } catch (error) { this.fail(error); throw error }
    finally { this.publish({ sending: false }) }
  }
  dispose(): void {
    if (this.disposed) return
    this.pending = undefined; this.cursor = undefined
    this.unread.clear(); this.receivedSequence = undefined
    this.publish({ messages: [], loading: false, sending: false, hasEarlier: false, hasMore: false, pendingText: undefined, error: '', unreadCount: 0 })
    this.disposed = true; this.abort.abort()
  }
}
