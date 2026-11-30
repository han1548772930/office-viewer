import type { OfficeServerClient } from './office-server-client'
import type { OfficePresenceMember, OfficePresenceValue } from './office-presence-value'

const HEARTBEAT_MS = 10_000
const PRESENCE_TTL_MS = 30_000
const UPDATE_MS = 120
const REFRESH_MS = 250
const RETRY_MS = 2_000

type PresenceTransport = Pick<OfficeServerClient, 'presence' | 'setPresence' | 'removePresence'>
type PresentMember = { member: OfficePresenceMember; deadline: number }

/** This owner has a different identity and lifetime from the durable edit journal. */
export class OfficePresenceSession {
  private readonly clientId = crypto.randomUUID()
  private readonly lifetime = new AbortController()
  private desired?: OfficePresenceValue
  private desiredKey?: string
  private writeTask?: Promise<void>
  private writeTimer?: ReturnType<typeof setTimeout>
  private writeAt = Infinity
  private possiblyPublished = false
  private activation = 0
  private readGeneration = 0
  private reading = false
  private readTimer?: ReturnType<typeof setTimeout>
  private expiryTimer?: ReturnType<typeof setTimeout>
  private peers: PresentMember[] = []
  private visibleKey = '[]'
  private closeTask?: Promise<void>

  private readonly client: PresenceTransport;
  private readonly unitId: string;
  private readonly userId: string;
  private readonly publish: (members: OfficePresenceMember[]) => void;
  constructor(client: PresenceTransport, unitId: string,
    userId: string, publish: (members: OfficePresenceMember[]) => void) {
    this.client = client; this.unitId = unitId; this.userId = userId; this.publish = publish;
    }

  update(value?: OfficePresenceValue): void {
    if (this.lifetime.signal.aborted) return
    const key = value === undefined ? undefined : JSON.stringify(value)
    if (key === this.desiredKey) return
    const wasActive = this.desired !== undefined
    this.desired = value
    this.desiredKey = key
    if (wasActive !== (value !== undefined)) {
      this.activation++
      if (value) this.refresh()
      else {
        clearTimeout(this.readTimer)
        this.readTimer = undefined
        this.peers = []
        this.publishCurrent()
      }
    }
    this.scheduleWrite(value ? UPDATE_MS : 0)
  }

  refresh(): void {
    if (!this.desired || this.lifetime.signal.aborted) return
    this.readGeneration++
    this.scheduleRead()
  }

  private scheduleWrite(delay: number): void {
    if (this.writeTask || this.lifetime.signal.aborted || (!this.desired && !this.possiblyPublished)) return
    const at = Date.now() + delay
    if (at >= this.writeAt) return
    clearTimeout(this.writeTimer)
    this.writeAt = at
    this.writeTimer = setTimeout(() => {
      this.writeTimer = undefined
      this.writeAt = Infinity
      const sent = this.desired
      const sentKey = this.desiredKey
      const task = this.write(sent)
      this.writeTask = task
      void task.then(() => this.finishWrite(sentKey, HEARTBEAT_MS), () => this.finishWrite(sentKey, RETRY_MS))
    }, delay)
  }

  private finishWrite(sentKey: string | undefined, delay: number): void {
    this.writeTask = undefined
    if (this.desired) this.scheduleWrite(this.desiredKey === sentKey ? delay : UPDATE_MS)
    else if (sentKey !== undefined) this.scheduleWrite(0)
  }

  private async write(value?: OfficePresenceValue): Promise<void> {
    if (value) {
      this.possiblyPublished = true
      await this.client.setPresence(this.unitId, this.clientId, value, { signal: AbortSignal.timeout(5_000) })
    } else if (this.possiblyPublished) {
      await this.client.removePresence(this.unitId, this.clientId, { signal: AbortSignal.timeout(2_500) })
      this.possiblyPublished = false
    }
  }

  private scheduleRead(): void {
    if (this.reading || this.readTimer !== undefined || !this.desired || this.lifetime.signal.aborted) return
    this.readTimer = setTimeout(() => {
      this.readTimer = undefined
      void this.read()
    }, REFRESH_MS)
  }

  private async read(): Promise<void> {
    const activation = this.activation
    const generation = this.readGeneration
    this.reading = true
    try {
      const page = await this.client.presence(this.unitId, { signal: this.lifetime.signal })
      if (this.lifetime.signal.aborted || this.activation !== activation) return
      const receivedAt = Date.now()
      this.peers = page.members
        .filter(member => member.expiresAt > page.serverTime && (member.userId !== this.userId || member.clientId !== this.clientId))
        .map(member => ({ member, deadline: receivedAt + Math.min(PRESENCE_TTL_MS, member.expiresAt - page.serverTime) }))
      this.publishCurrent()
    } catch {
      // The current list expires independently. A later server event retries it.
    } finally {
      this.reading = false
      if (this.readGeneration !== generation) this.scheduleRead()
    }
  }

  private publishCurrent(): void {
    clearTimeout(this.expiryTimer)
    const now = Date.now()
    this.peers = this.peers.filter(peer => peer.deadline > now)
    let deadline = Infinity
    for (const peer of this.peers) deadline = Math.min(deadline, peer.deadline)
    if (Number.isFinite(deadline)) this.expiryTimer = setTimeout(() => this.publishCurrent(), deadline - now)
    const members = this.peers.map(peer => peer.member)
    const key = JSON.stringify(members.map(member => [member.userId, member.clientId, member.displayName, member.value]))
    if (key === this.visibleKey) return
    this.visibleKey = key
    this.publish(members)
  }

  close(): Promise<void> {
    if (this.closeTask) return this.closeTask
    this.lifetime.abort()
    clearTimeout(this.writeTimer)
    clearTimeout(this.readTimer)
    clearTimeout(this.expiryTimer)
    const retired = async () => {
      try { await this.writeTask } catch { /* The write may have reached the server. */ }
      try { await this.write() } catch { /* The service expires abandoned presence. */ }
    }
    this.closeTask = retired()
    return this.closeTask
  }
}
