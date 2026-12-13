import { pdfMentionKey, pdfMentionTargets, type PdfMentionNotice } from '../features/pdf/pdf-annotation-mentions.ts'
import type { OfficeDirectoryPage, OfficeDirectoryQuery } from '../features/collaboration/office-external-access.ts'
import { shallowReactive, watch } from 'vue'
import type { OfficeStudio } from './office-studio.ts'
import { pdfUnitsFor, type FPdf, type PdfExportOptions, type PdfOpenOptions, type PdfSnapshot } from './pdf-facade.ts'
import { OfficeServerPdfTransport } from '../features/collaboration/pdf-server-document.ts'
import type { OfficeServerClient } from '../features/collaboration/office-server-client.ts'
import { OfficeServerError, type OfficeServerAction, type OfficeServerGrant, type OfficeServerPolicy, type SyncSnapshot, type SyncValue } from '../features/collaboration/office-server-protocol.ts'
import { IndexedDbSyncJournal, type SyncJournal } from '../features/collaboration/sync-journal.ts'
import { connectOfficeServerPdf, invalidateOfflineOfficeServerPdf, isPdfOfflineTransportFailure, readOfflineOfficeServerPdf,
  type OfficeServerOfflinePdf, type OfficeServerPdfSession } from '../features/collaboration/pdf-server-sync.ts'
import type { SyncConnectionState } from '../features/collaboration/sync-unit-session.ts'
import { assertOfficePdfPolicyChange, officePdfFormFieldAllowed } from '../features/collaboration/pdf-server-permissions.ts'
import { OfficeChatSession, type OfficeChatState } from '../features/collaboration/office-chat-session.ts'
import { OfficePresenceSession } from '../features/collaboration/office-presence-session.ts'
import type { OfficePresenceMember } from '../features/collaboration/office-presence-value.ts'

export interface PdfServerOptions {
  server: OfficeServerPdfTransport | OfficeServerClient
  journal?: SyncJournal
}

export interface PdfServerOpenOptions extends PdfOpenOptions, PdfServerOptions {}

export interface PdfConfirmedExportOptions extends PdfExportOptions {
  server?: PdfServerOptions['server']
  serverRevision?: number
  password?: string
}

function pdfTransport(server: PdfServerOptions['server']): OfficeServerPdfTransport {
  return server instanceof OfficeServerPdfTransport ? server : new OfficeServerPdfTransport(server)
}

function hasPdfAction(policy: OfficeServerPolicy, userId: string, action: OfficeServerAction): boolean {
  return policy.capabilities[action] || (policy.actionCeiling === undefined || policy.actionCeiling.includes(action))
    && policy.grants.some(grant => !grant.deny && (grant.userId === userId || grant.userId === '*') && grant.actions.includes(action))
}

interface PdfServerBinding {
  readonly signal: AbortSignal
  readonly transport: OfficeServerPdfTransport
  readonly current: () => void
  readonly password?: string
  policy: OfficeServerPolicy
  session?: OfficeServerPdfSession
  state?: SyncConnectionState
  chat?: OfficeChatSession
  chatState?: OfficeChatState
  members?: readonly OfficePresenceMember[]
  unreadMentions?: readonly PdfMentionNotice[]
}

function pdfServerEventType(value: SyncValue): SyncValue | undefined {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return
  const event = value.event
  if (event && typeof event === 'object' && !Array.isArray(event)) return event.type
}

const serverUnits = new WeakMap<OfficeStudio, PdfServerUnits>()
export function pdfServerUnitsFor(studio: OfficeStudio): PdfServerUnits {
  const owner = studio.authority
  let bindings = serverUnits.get(owner)
  if (!bindings) {
    bindings = new PdfServerUnits(owner)
    serverUnits.set(owner, bindings)
  }
  return bindings
}

class PdfServerUnits {
  private readonly bindings = shallowReactive(new Map<string, PdfServerBinding>())
  private readonly opening = new Set<string>()
  private readonly lifetime = new AbortController()
  private readonly studio: OfficeStudio

  constructor(studio: OfficeStudio) {
    this.studio = studio
    studio.events.addEvent('LifeCycleChanged', event => { if (event.stage === 'disposed') this.lifetime.abort() })
  }

  private signal(signal?: AbortSignal): AbortSignal {
    return signal ? AbortSignal.any([signal, this.lifetime.signal]) : this.lifetime.signal
  }

  private async authenticate(transport: OfficeServerPdfTransport, signal: AbortSignal): Promise<() => void> {
    signal.throwIfAborted()
    const prior = this.studio.currentUserId
    const { userId } = await transport.client.identity({ signal })
    signal.throwIfAborted()
    if (prior !== this.studio.currentUserId || !this.studio.bindAuthenticatedServerIdentity(userId)) {
      throw new OfficeServerError('AUTH_CHANGED', '当前用户与 PDF 服务端身份不一致。', 401)
    }
    return () => {
      signal.throwIfAborted()
      if (this.studio.isDisposed || this.studio.currentUserId !== userId) {
        throw new OfficeServerError('AUTH_CHANGED', 'PDF 服务端身份已更换。', 401)
      }
    }
  }

  async import(source: File | string, options: PdfOpenOptions & Partial<PdfServerOptions> = {}): Promise<string> {
    const units = pdfUnitsFor(this.studio)
    if (!options.server) {
      if (source instanceof File) return (await units.open(source, options)).getId()
      return (await units.restore(await units.importSnapshot(source, options), options)).getId()
    }
    const transport = pdfTransport(options.server), signal = this.signal(options.signal)
    const current = await this.authenticate(transport, signal)
    const snapshot = await units.importSnapshot(source, { ...options, signal })
    current()
    await transport.create(snapshot, { signal })
    current()
    return snapshot.id
  }

  async load(unitId: string, options: PdfServerOpenOptions): Promise<FPdf> {
    const units = pdfUnitsFor(this.studio), transport = pdfTransport(options.server)
    const existing = this.bindings.get(unitId)
    if (existing && existing.transport.client === transport.client && existing.session) {
      existing.current()
      if (options.makeCurrent !== false) units.setActive(unitId)
      const pdf = units.get(unitId)
      if (pdf) return pdf
    }
    if (units.hasId(unitId) || this.opening.has(unitId)) throw new OfficeServerError('SYNC_IN_USE', 'PDF 文档已打开或正在连接。')
    this.opening.add(unitId)
    const signal = this.signal(options.signal)
    const journal = options.journal ?? new IndexedDbSyncJournal()
    let pdf: FPdf | undefined
    let bindingOwnsJournal = false
    try {
      let opened: { snapshot: PdfSnapshot; policy: OfficeServerPolicy; confirmed: SyncSnapshot }
      let offlineInitial: OfficeServerOfflinePdf | undefined
      try {
        const current = await this.authenticate(transport, signal)
        const policy = await transport.client.permissions(unitId, { signal })
        if (policy.unitId !== unitId || !policy.capabilities.view || (policy.validUntil ?? Infinity) <= Date.now()) {
          throw new OfficeServerError('PERMISSION_DENIED', '当前用户无权打开此 PDF。', 403)
        }
        const { snapshot, confirmed } = await transport.load(unitId, { signal })
        current()
        opened = { snapshot, policy, confirmed }
      } catch (reason) {
        if (reason instanceof OfficeServerError && (reason.status === 401 || reason.status === 403)) {
          await invalidateOfflineOfficeServerPdf(unitId, transport, journal, { signal }).catch(() => {})
        }
        if (!isPdfOfflineTransportFailure(reason)) throw reason
        offlineInitial = await readOfflineOfficeServerPdf(unitId, transport, journal, { signal })
        if (!this.studio.bindAuthenticatedServerIdentity(offlineInitial.userId)) {
          throw new OfficeServerError('AUTH_CHANGED', '离线记录与当前工作台用户不一致。', 401)
        }
        opened = offlineInitial
      }
      const { snapshot, policy } = opened
      const userId = this.studio.currentUserId
      if (policy.unitId !== unitId || !policy.capabilities.view) throw new OfficeServerError('PERMISSION_DENIED', '当前用户无权打开此 PDF。', 403)
      pdf = await units.restore(snapshot, { ...options, id: unitId, signal, makeCurrent: false })
      signal.throwIfAborted()
      if (userId !== this.studio.currentUserId) throw new DOMException('PDF synchronization owner changed.', 'AbortError')
      bindingOwnsJournal = !options.journal
      await this.bind(pdf, transport, policy, options, journal, offlineInitial, offlineInitial ? undefined : opened.confirmed)
      signal.throwIfAborted()
      if (userId !== this.studio.currentUserId) throw new DOMException('PDF synchronization owner changed.', 'AbortError')
      if (options.makeCurrent !== false) units.setActive(unitId)
      return pdf
    } catch (reason) {
      if (pdf) units.close(pdf.getId())
      throw reason
    } finally {
      this.opening.delete(unitId)
      if (!options.journal && !bindingOwnsJournal) journal.dispose()
    }
  }

  async persist(unitId: string, options: PdfServerOpenOptions): Promise<void> {
    const units = pdfUnitsFor(this.studio), pdf = units.get(unitId)
    if (!pdf || this.bindings.has(unitId) || this.opening.has(unitId)) throw new OfficeServerError('SYNC_IN_USE', 'PDF 已连接、正在连接或已关闭。')
    const signal = this.signal(options.signal), transport = pdfTransport(options.server)
    this.opening.add(unitId)
    try {
      const current = await this.authenticate(transport, signal)
      if (!units.workbench.prepareOutput(unitId)) throw new Error('请完成 PDF 的当前输入再保存。')
      const revision = pdf.getRevision()
      const { confirmed } = await transport.create(pdf.save(), { signal })
      current()
      const policy = await transport.client.permissions(unitId, { signal })
      current()
      if (pdf.getRevision() !== revision || policy.unitId !== unitId || !policy.capabilities.view) {
        throw new OfficeServerError('SYNC_OWNER_CHANGED', 'PDF 内容或访问权限已变化。可以按文档标识打开已创建的服务端版本。')
      }
      await this.bind(pdf, transport, policy, options, options.journal, undefined, confirmed)
    } finally { this.opening.delete(unitId) }
  }

  private async bind(pdf: FPdf, transport: OfficeServerPdfTransport, initialPolicy: OfficeServerPolicy, options: PdfServerOpenOptions,
    journal = options.journal ?? new IndexedDbSyncJournal(), offlineInitial?: OfficeServerOfflinePdf, confirmedInitial?: SyncSnapshot): Promise<void> {
    const unitId = pdf.getId(), units = pdfUnitsFor(this.studio), userId = this.studio.currentUserId
    const captured = units.captureSynchronizedUnit(unitId)
    const controller = new AbortController()
    const signal = this.signal(controller.signal)
    const abortOpening = () => controller.abort(options.signal?.reason)
    if (options.signal?.aborted) abortOpening()
    else options.signal?.addEventListener('abort', abortOpening, { once: true })
    const current = () => {
      signal.throwIfAborted()
      if (this.studio.currentUserId !== userId || !captured.current()) throw new DOMException('PDF synchronization owner changed.', 'AbortError')
    }
    const binding = shallowReactive<PdfServerBinding>({ transport, current, signal, policy: initialPolicy, password: options.password })
    const presence = new OfficePresenceSession(transport.client, unitId, userId, members => { binding.members = members })
    const clearChat = () => { binding.chat?.dispose(); binding.chat = undefined; binding.chatState = undefined }
    const pruneMentions = pdf.subscribe(() => {
      if (!binding.unreadMentions?.length) return
      if (!pdf.can('view')) { binding.unreadMentions = undefined; return }
      const targets = pdfMentionTargets(captured.read().pages, userId)
      const remaining = binding.unreadMentions.filter(({ pageId, annotationId }) => targets.has(pdfMentionKey(pageId, annotationId)))
      if (remaining.length !== binding.unreadMentions.length) binding.unreadMentions = Object.freeze(remaining)
    })
    let released = false
    const release = () => {
      if (released) return
      released = true
      controller.abort()
      pruneMentions.dispose()
      binding.unreadMentions = undefined
      clearChat()
      void presence.close().catch(() => {})
      stopUserWatch()
      onClose.dispose()
      writeGuard.dispose()
      formGuard.dispose()
      permission.dispose()
      if (this.bindings.get(unitId) === binding) this.bindings.delete(unitId)
      const session = binding.session
      session?.dispose()
      if (!options.journal) {
        if (session) void session.drained().finally(() => journal.dispose()).catch(() => {})
        else journal.dispose()
      }
    }
    const permission = units.providePermission(unitId, ({ userId: subject, action, operation }) => {
      const { policy } = binding
      if (subject !== userId || signal.aborted || !policy.capabilities.view || (policy.validUntil ?? Infinity) <= Date.now()) return false
      if (operation === 'annotate') return hasPdfAction(policy, userId, 'comment') || hasPdfAction(policy, userId, 'edit')
      return action === 'edit' ? hasPdfAction(policy, userId, 'edit') : policy.capabilities[action]
    })
    const writeGuard = captured.guardWrite((before, after) => { current(); assertOfficePdfPolicyChange(binding.policy, userId, before, after) })
    const formGuard = captured.guardFormField((fieldId, pageIds) => {
      current()
      return officePdfFormFieldAllowed(binding.policy, userId, fieldId, pageIds)
    })
    const stopUserWatch = watch(() => this.studio.currentUserId, value => { if (value !== userId) units.close(unitId) }, { flush: 'sync' })
    const onClose = captured.onClose(release)
    this.bindings.set(unitId, binding)
    try {
      const session = await connectOfficeServerPdf(pdf, transport, { journal, userId, assertCurrent: current,
        readSnapshot: captured.read,
        applySnapshot: async (snapshot, revision, signal, sameSource) => {
          const before = binding.session && pdfMentionTargets(captured.read().pages, userId)
          const applied = await captured.apply(snapshot, revision, { signal, password: options.password }, sameSource)
          if (applied && before && !released && pdf.can('view')) {
            const after = pdfMentionTargets(captured.read().pages, userId)
            const added = Array.from(after, ([key, notice]) => before.has(key) ? undefined : notice)
              .filter((x): x is PdfMentionNotice => !!x)
            if (added.length) binding.unreadMentions = Object.freeze([...(binding.unreadMentions ?? []), ...added])
          }
          return applied
        },
        onState: state => {
          binding.state = state
          presence.update(binding.policy.capabilities.view && (state.status === 'ready' || state.status === 'syncing')
            ? { version: 1, revision: state.serverRevision } : undefined)
        },
        onEvents: (events, resync) => {
          const types = new Set(events.map(pdfServerEventType))
          if (resync || types.has('presence') || types.has('permissions')) presence.refresh()
          if (resync || types.has('chat')) void binding.chat?.refresh().catch(() => {})
        },
        onViewRejected: () => {
          binding.unreadMentions = undefined
          const policy = binding.policy
          binding.policy = { ...policy, capabilities: { ...policy.capabilities, view: false } }
          clearChat()
          presence.update(undefined)
          if (captured.current()) units.refreshPermission(unitId)
        },
        onPolicy: policy => {
          current()
          if (policy.unitId !== unitId) throw new OfficeServerError('PROTOCOL_INVALID', 'PDF 权限属于另一文档。')
          const previous = binding.policy
          binding.policy = policy
          if (!policy.capabilities.view || !policy.capabilities.chat) clearChat()
          if (!policy.capabilities.view) {
            binding.unreadMentions = undefined
            presence.update(undefined)
          }
          if (previous.generation !== policy.generation || previous.validUntil !== policy.validUntil
            || Object.keys(policy.capabilities).some(key => policy.capabilities[key as keyof typeof policy.capabilities]
              !== previous.capabilities[key as keyof typeof policy.capabilities])) units.refreshPermission(unitId)
        },
        signal, offlineInitial, confirmedInitial,
      })
      if (released) { session.dispose(); throw new DOMException('PDF synchronization closed.', 'AbortError') }
      binding.session = session
      current()
    } catch (reason) { release(); throw reason }
    finally { options.signal?.removeEventListener('abort', abortOpening) }
  }

  binding(unitId: string): Readonly<PdfServerBinding> | undefined { return this.bindings.get(unitId) }

  async queryMembers(unitId: string, query: OfficeDirectoryQuery, signal?: AbortSignal): Promise<OfficeDirectoryPage> {
    const binding = this.requireBinding(unitId), generation = binding.policy.generation
    const pdf = pdfUnitsFor(this.studio).get(unitId), revision = pdf?.getRevision()
    const scoped = signal ? AbortSignal.any([binding.signal, signal]) : binding.signal
    const check = () => {
      scoped.throwIfAborted()
      binding.current()
      if (binding.policy.generation !== generation || !pdf?.can('view') || pdf.getRevision() !== revision) {
        throw new OfficeServerError('DIRECTORY_CHANGED', 'PDF 或成员目录已更新，请重新查询。')
      }
    }
    check()
    const result = await binding.transport.client.members(unitId, query, { signal: scoped })
    check()
    return result
  }

  unread(unitId: string): readonly PdfMentionNotice[] {
    const binding = this.requireBinding(unitId)
    if (!pdfUnitsFor(this.studio).get(unitId)?.can('view')) throw new OfficeServerError('PERMISSION_DENIED', '无权查看此 PDF。', 403)
    return binding.unreadMentions ?? []
  }

  markRead(unitId: string, pageId: string, annotationId: string): boolean {
    const notices = this.unread(unitId)
    const remaining = notices.filter(item => item.pageId !== pageId || item.annotationId !== annotationId)
    if (remaining.length === notices.length) return false
    this.requireBinding(unitId).unreadMentions = Object.freeze(remaining)
    return true
  }

  flush(unitId: string): Promise<void> {
    const binding = this.requireBinding(unitId)
    return binding.session!.flush().then(() => { binding.current() })
  }

  disconnect(unitId: string): void {
    if (this.bindings.has(unitId)) pdfUnitsFor(this.studio).close(unitId)
  }

  chat(unitId: string): OfficeChatSession | undefined {
    const binding = this.bindings.get(unitId)
    if (!binding?.session) return
    const userId = this.studio.currentUserId
    const current = () => {
      binding.current()
      if (!binding.policy.capabilities.view || !binding.policy.capabilities.chat
        || (binding.policy.validUntil ?? Infinity) <= Date.now() || this.studio.currentUserId !== userId) {
        throw new OfficeServerError('PERMISSION_DENIED', '当前用户无权访问 PDF 聊天。', 403)
      }
    }
    current()
    return binding.chat ??= new OfficeChatSession(binding.transport.client, unitId, userId, current, state => { binding.chatState = state })
  }

  async replacePermissions(unitId: string, generation: number, grants: OfficeServerGrant[]): Promise<void> {
    const binding = this.requireBinding(unitId)
    if (!binding.policy.canManage || binding.policy.generation !== generation) {
      throw new OfficeServerError('PERMISSION_DENIED', '当前用户无权修改这些 PDF 权限。', 403)
    }
    const policy = await binding.transport.client.setPermissions(unitId, generation, grants, { signal: this.lifetime.signal })
    binding.current()
    if (policy.unitId !== unitId || policy.generation <= generation) throw new OfficeServerError('PROTOCOL_INVALID', 'PDF 权限确认无效。')
    if (policy.generation < binding.policy.generation) return
    binding.policy = policy
    pdfUnitsFor(this.studio).refreshPermission(unitId)
  }

  export(unitId: string, options: PdfConfirmedExportOptions = {}): Promise<File> {
    const { server, serverRevision, password, ...output } = options
    const binding = this.bindings.get(unitId)
    const transport = server ? pdfTransport(server) : binding?.transport
    const units = pdfUnitsFor(this.studio)
    if (!transport && serverRevision === undefined) {
      const pdf = units.get(unitId)
      return pdf ? pdf.exportPdf(output) : Promise.reject(new Error('PDF unit not found.'))
    }
    if (!transport) return Promise.reject(new Error('No PDF server is available for this revision.'))
    const sameClient = binding?.transport.client === transport.client
    const owner = this.signal(output.signal)
    const signal = binding ? AbortSignal.any([owner, binding.signal]) : owner
    return this.authenticate(transport, signal).then(async current => {
      const check = () => {
        current()
        binding?.current()
        if (binding !== this.bindings.get(unitId)) throw new DOMException('PDF binding changed.', 'AbortError')
        if (binding && !units.get(unitId)?.can('export')) {
          throw new OfficeServerError('PERMISSION_DENIED', '当前用户无权导出此 PDF。', 403)
        }
      }
      check()
      let revision = serverRevision
      if (binding && sameClient && output.asCopy === true && revision === undefined) {
        if (!binding.session) throw new OfficeServerError('SYNC_BLOCKED', 'PDF 正在连接服务器。')
        revision = await binding.session.confirmExportRevision(signal)
        check()
      }
      const file = await transport.exportConfirmed(unitId, snapshot => {
        check()
        return units.exportConfirmedSnapshot(snapshot, { ...output, signal, password: password ?? (sameClient ? binding?.password : undefined) }, sameClient)
      }, { revision, signal })
      check()
      return file
    })
  }

  history(unitId: string, beforeRevision?: number, signal?: AbortSignal) {
    const binding = this.requireBinding(unitId)
    return this.authenticate(binding.transport, this.signal(signal)).then(async current => {
      const versions = await binding.transport.history(unitId, beforeRevision, { signal: this.signal(signal) })
      current()
      binding.current()
      return versions
    })
  }

  async previewVersion(unitId: string, revision: number, signal?: AbortSignal): Promise<{ pdf: FPdf; dispose(): void }> {
    const binding = this.requireBinding(unitId), scoped = this.signal(signal)
    const current = await this.authenticate(binding.transport, scoped)
    const { snapshot } = await binding.transport.load(unitId, { revision, signal: scoped })
    current()
    binding.current()
    const units = pdfUnitsFor(this.studio)
    const pdf = await units.restore(snapshot, { id: `pdf-history-${crypto.randomUUID()}`, makeCurrent: false, password: binding.password, signal: scoped })
    const id = pdf.getId(), dispose = () => units.close(id)
    try {
      current()
      binding.current()
      units.providePermission(id, ({ action }) => {
        binding.current()
        return action === 'view' && binding.policy.capabilities.view
      })
      return { pdf, dispose }
    } catch (reason) {
      dispose()
      throw reason
    }
  }

  async restore(unitId: string, sourceRevision: number, signal?: AbortSignal): Promise<number> {
    if (!this.studio.pdfEditorEnabled) throw new OfficeServerError('PERMISSION_DENIED', '当前 PDF 工作台配置为只读。', 403)
    const binding = this.requireBinding(unitId)
    const session = binding.session!
    const scoped = this.signal(signal)
    const current = await this.authenticate(binding.transport, scoped)
    await session.flush()
    current()
    binding.current()
    const { serverRevision, pendingCount } = session.state
    if (!binding.policy.capabilities.restore || pendingCount) throw new OfficeServerError('SYNC_BLOCKED', '当前权限或同步状态不允许恢复 PDF 版本。')
    const change = await binding.transport.restore(unitId, {
      requestId: crypto.randomUUID(), clientId: `pdf-restore-${crypto.randomUUID()}`, baseServerRevision: serverRevision, sourceRevision,
    }, { signal: scoped })
    current()
    binding.current()
    await session.flush()
    current()
    binding.current()
    return change.serverRevision
  }

  private requireBinding(unitId: string): PdfServerBinding {
    const binding = this.bindings.get(unitId)
    if (!binding?.session) throw new Error('此 PDF 未连接服务端。')
    binding.current()
    return binding
  }
}
