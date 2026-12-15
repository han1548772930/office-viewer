import assert from 'node:assert/strict'
import { test } from 'vitest'
import { validatePdfTextEdits } from '../src/features/pdf/pdf-page-plan.ts'
import type { PdfSnapshot } from '../src/api/pdf-facade.ts'
import { OfficeServerClient } from '../src/features/collaboration/office-server-client.ts'
import type { OfficeServerPolicy, SyncChangeset, SyncRecord, SyncRequest, SyncSnapshot } from '../src/features/collaboration/office-server-protocol.ts'
import { assertOfficePdfPolicyChange } from '../src/features/collaboration/pdf-server-permissions.ts'
import { pdfHistoryItems } from '../src/features/collaboration/pdf-history-versions.ts'
import { officePdfAuthorFields, officePdfSnapshotPage, OfficeServerPdfTransport, type OfficePdfResourceCache } from '../src/features/collaboration/pdf-server-document.ts'
import { connectOfficeServerPdf, invalidateOfflineOfficeServerPdf, isPdfOfflineTransportFailure, readOfflineOfficeServerPdf, type OfficeServerPdfConnectOptions } from '../src/features/collaboration/pdf-server-sync.ts'
import type { SyncJournal, SyncJournalRecord } from '../src/features/collaboration/sync-journal.ts'
import { applySyncMutations } from '../src/features/collaboration/sync-mutations.ts'

const unitId = 'test-pdf', userId = 'pdf-owner'
const original: PdfSnapshot = {
  version: 1, id: unitId, name: 'Report', source: new Blob(['PDF fixture bytes'], { type: 'application/pdf' }),
  pages: [{ id: 'first-page', sourceIndex: 0, width: 240, height: 320, rotation: 0 }],
}

test('PDF version history groups adjacent local dates and preserves the server revision order', () => {
  const versions = [
    { revision: 6, timestamp: new Date(2026, 11, 12, 15).getTime(), userId: 'owner', label: 'Review' },
    { revision: 5, timestamp: new Date(2026, 11, 12, 8).getTime() },
    { revision: 4, timestamp: new Date(2026, 11, 11, 23, 55).getTime() },
    { revision: 3, timestamp: new Date(2026, 11, 12, 0, 5).getTime() },
    { revision: 2, timestamp: Number.MAX_SAFE_INTEGER },
  ]
  const history = pdfHistoryItems(versions)
  assert.deepEqual(history.map(item => item.key), ['day-6', 'version-6', 'version-5', 'day-4', 'version-4',
    'day-3', 'version-3', 'day-2', 'version-2'])
  assert.deepEqual(history.filter(item => item.kind === 'version').map(item => item.version), versions)
  assert.deepEqual(history.at(-2), { kind: 'day', key: 'day-2', timestamp: null })
})

test('the collaborative PDF page keeps source object claims and the legacy edit prefix', () => {
  const page = { ...original.pages[0]!, sourceContentObjectIds: ['native-text-s8g0r0-3', 'native-image-s8g0r0-8'],
    textEdits: [{ query: 'source', replacement: 'current', wholeWord: true, matchCase: true, expectedCount: 1 },
      { query: 'raw', replacement: 'updated', wholeWord: true, matchCase: true, expectedCount: 1, unmanagedSourceOnly: true as const,
        joinAdjacentShows: true as const, joinFontChanges: true as const }],
    textEditsBeforeObjects: 1 }
  const wire = officePdfAuthorFields({ ...original, pages: [page] }).pages[0]!
  assert.deepEqual(officePdfSnapshotPage(structuredClone(wire)), page)
})

test('PDF replay rejects holes and incompatible adjacent-show records before dispatch', () => {
  const edit = { query: 'ab', replacement: 'c', matchCase: true, wholeWord: true, expectedCount: 1,
    unmanagedSourceOnly: true as const, joinAdjacentShows: true as const }
  const page = { ...original.pages[0]!, sourceContentObjectIds: [], textEdits: [edit] }
  assert.doesNotThrow(() => validatePdfTextEdits([page]))
  assert.throws(() => validatePdfTextEdits([{ ...page, textEdits: [{ ...edit, joinAdjacentShows: undefined, joinFontChanges: true }] }]), TypeError)
  assert.throws(() => validatePdfTextEdits([{ ...page, textEdits: [{ ...edit, joinFontChanges: undefined, joinTextStyles: true }] }]), TypeError)
  assert.throws(() => validatePdfTextEdits([{ ...page, textEdits: [{ ...edit, joinFormPaints: true }] }]), TypeError)
  assert.throws(() => validatePdfTextEdits([{ ...page, textEdits: [{ ...edit, occurrence: undefined, unmanagedSourceOnly: true,
    joinTextStyles: true, joinFormPaints: true }] }]), TypeError)
  const ordinal = { ...edit, occurrence: 0, unmanagedSourceOnly: undefined }
  assert.doesNotThrow(() => validatePdfTextEdits([{ ...page, textEdits: [ordinal], textEditsBeforeObjects: 1 }]))
  assert.throws(() => validatePdfTextEdits([{ ...page, textEdits: [{ ...ordinal, occurrence: 16_000 }] }]), TypeError)
  assert.throws(() => validatePdfTextEdits([{ ...page, textEdits: Array(1) }]), TypeError)
  assert.throws(() => validatePdfTextEdits([{ ...page, textEditsBeforeObjects: 1 }]), TypeError)
  assert.throws(() => validatePdfTextEdits([{ ...page, textEdits: [{ ...edit, occurrence: 0 }] }]), TypeError)
  assert.throws(() => validatePdfTextEdits([{ ...page, textEdits: [{ ...edit, unmanagedSourceOnly: undefined }] }]), TypeError)
})

test('PDF layer order uses stable wire ids and requires comment permission even for an editor', () => {
  const snapshot = (annotationOrder: string[]): PdfSnapshot => ({ ...original, pages: [{ ...original.pages[0]!, annotationOrder }] })
  const before = snapshot(['a', 'b']), after = snapshot(['b', 'a'])
  const wire = officePdfAuthorFields(after).pages[0]!
  assert.deepEqual(wire.annotationOrder, [{ id: 'b' }, { id: 'a' }])
  assert.deepEqual(officePdfSnapshotPage(structuredClone(wire)), after.pages[0])
  const policy: OfficeServerPolicy = { protocolVersion: 1, unitId, generation: 1, grants: [], canManage: false,
    capabilities: { view: true, edit: false, copy: false, comment: true, chat: false, export: false, print: false, manage: false, restore: false } }
  assert.doesNotThrow(() => assertOfficePdfPolicyChange(policy, userId, before, after))
  assert.throws(() => assertOfficePdfPolicyChange(policy, userId, before, { ...after, name: 'blocked' }))
  policy.capabilities.edit = true
  policy.capabilities.comment = false
  assert.throws(() => assertOfficePdfPolicyChange(policy, userId, before, after))
})

function gate() {
  let release!: () => void
  const promise = new Promise<void>(resolve => { release = resolve })
  return { release, promise }
}

class MemoryJournal implements SyncJournal {
  private readonly units = new Map<string, SyncJournalRecord>()
  private readonly resources = new Map<string, Blob>()
  async read(server: string, user: string, unit: string) {
    const record = this.units.get(JSON.stringify([server, user, unit]))
    return record && structuredClone(record)
  }
  async write(record: SyncJournalRecord) {
    this.units.set(JSON.stringify([record.server, record.userId, record.unitId]), structuredClone(record))
  }
  async readResource(server: string, user: string, unit: string, resource: string) {
    return this.resources.get(JSON.stringify([server, user, unit, resource]))
  }
  async writeResource(server: string, user: string, unit: string, resource: string, data: Blob) {
    this.resources.set(JSON.stringify([server, user, unit, resource]), data)
  }
  async remove(server: string, user: string, unit: string) { this.units.delete(JSON.stringify([server, user, unit])) }
  dispose() {}
}

class Author {
  snapshot: PdfSnapshot
  private revision = 0
  private readonly listeners = new Set<() => void>()
  constructor(snapshot = original) { this.snapshot = snapshot }
  getId() { return this.snapshot.id }
  getRevision() { return this.revision }
  subscribe(listener: () => void) {
    this.listeners.add(listener)
    return { dispose: () => { this.listeners.delete(listener) } }
  }
  edit(rotation: PdfSnapshot['pages'][number]['rotation']) {
    this.publish({ ...this.snapshot, pages: [{ ...this.snapshot.pages[0]!, rotation }] })
  }
  private publish(snapshot: PdfSnapshot) {
    this.snapshot = snapshot
    this.revision++
    for (const listener of this.listeners) listener()
  }
  options(journal: SyncJournal, overrides: Partial<OfficeServerPdfConnectOptions> = {}): OfficeServerPdfConnectOptions {
    return {
      journal, userId, assertCurrent() {}, readSnapshot: () => this.snapshot,
      applySnapshot: async (snapshot, revision) => {
        if (this.revision !== revision) return false
        this.publish(snapshot)
        return true
      },
      ...overrides,
    }
  }
}

class ServerStub {
  readonly media = new Map<string, Blob>()
  readonly versions: SyncSnapshot[] = []
  readonly changes: SyncChangeset[] = []
  online = true
  revoked = false
  denyWriteAndDisconnect = false
  exportAllowed = true
  readonly exportRequests: number[] = []
  networkRequests = 0

  connect(token = 'known-credential') {
    return new OfficeServerClient({ baseUrl: 'https://office.example.test', token: () => token, fetch: this.fetch })
  }

  private policy(guest: boolean): OfficeServerPolicy {
    return { protocolVersion: 1, unitId, generation: 1, canManage: !guest, grants: [],
      capabilities: { view: true, edit: !guest, copy: !guest, comment: !guest, chat: !guest, export: !guest && this.exportAllowed,
        print: !guest, manage: !guest, restore: !guest },
      ...(guest ? { actionCeiling: ['view'], validUntil: Date.now() + 60_000 } : {}),
    }
  }

  private readonly fetch: typeof globalThis.fetch = async (input, options) => {
    this.networkRequests++
    if (!this.online) throw new TypeError('fixture network unavailable')
    if (this.revoked) return Response.json({ error: { code: 'AUTH_REQUIRED', message: 'Credential revoked' } }, { status: 401 })
    const url = new URL(String(input))
    const guest = new Headers(options?.headers).get('Authorization') === 'Bearer guest-credential'
    if (url.pathname.endsWith('/me')) return Response.json({ protocolVersion: 1, userId, displayName: userId,
      ...(guest ? { externalAccess: { accessId: 'guest', unitId, userId, displayName: userId, issuerId: 'issuer',
        actions: ['view'], revoked: false, generation: 0, createdAt: 0, acceptedAt: 0, expiresAt: Date.now() + 60_000 } } : {}),
    })
    if (url.pathname.endsWith('/permissions')) return Response.json(this.policy(guest))
    if (url.pathname.endsWith('/snapshot')) {
      const revision = Number(url.searchParams.get('revision') ?? this.versions.length - 1)
      if (url.searchParams.get('purpose') === 'pdf-export') this.exportRequests.push(revision)
      return Response.json(this.versions[revision])
    }
    if (url.pathname.endsWith('/changesets')) {
      if (options?.method === 'POST') {
        if (this.denyWriteAndDisconnect) {
          this.online = false
          return Response.json({ error: { code: 'PERMISSION_DENIED', message: 'Write denied' } }, { status: 403 })
        }
        const request = JSON.parse(String(options.body)) as SyncRequest, latest = this.versions.at(-1)!
        assert.equal(request.baseServerRevision, latest.revision)
        const serverRevision = latest.revision + 1
        const change: SyncChangeset = { ...request, unitId, userId, timestamp: serverRevision, serverRevision }
        this.changes.push(change)
        this.versions.push({ ...latest, revision: serverRevision, timestamp: serverRevision, model: applySyncMutations(latest.model, request.mutations) })
        return Response.json(change)
      }
      const afterRevision = Number(url.searchParams.get('afterRevision')), revision = this.versions.length - 1
      return Response.json({ protocolVersion: 1, unitId, afterRevision, revision, hasMore: false, changesets: this.changes.slice(afterRevision) })
    }
    if (url.pathname.endsWith('/events')) return new Promise<Response>((_resolve, reject) => {
      const signal = options?.signal
      assert.ok(signal)
      signal.throwIfAborted()
      signal.addEventListener('abort', () => reject(signal.reason), { once: true })
    })
    const media = this.media.get(decodeURIComponent(url.pathname.split('/').at(-1)!))
    if (media) return new Response(media)
    throw new Error('Unexpected test server request ' + url.pathname)
  }
}

async function fixture(snapshot = original) {
  const server = new ServerStub(), client = server.connect(), transport = new OfficeServerPdfTransport(client)
  const model = await transport.encodeLocal(snapshot, {
    read: async reference => server.media.get(reference.mediaId),
    write: async (reference, blob) => { server.media.set(reference.mediaId, blob) },
  })
  server.versions.push({ protocolVersion: 1, unitId, revision: 0, timestamp: 0, model })
  return { server, client, transport, journal: new MemoryJournal() }
}

test('PDF cold reopen verifies the original credential and local resources, then persists a reconnect rejection', async () => {
  const { server, client, transport, journal } = await fixture()
  const open = new Author()
  const first = await connectOfficeServerPdf(open, transport, open.options(journal))
  first.dispose()
  await first.drained()
  client.dispose()

  server.online = false
  const otherClient = server.connect('different-credential')
  const offlineClient = server.connect(), offlineTransport = new OfficeServerPdfTransport(offlineClient)
  let reopened: Awaited<ReturnType<typeof connectOfficeServerPdf>> | undefined
  try {
    await assert.rejects(readOfflineOfficeServerPdf(unitId, new OfficeServerPdfTransport(otherClient), journal), { code: 'OFFLINE_UNAVAILABLE' })
    const networkRequests = server.networkRequests
    const offline = await readOfflineOfficeServerPdf(unitId, offlineTransport, journal)
    assert.equal(await offline.snapshot.source?.text(), await original.source?.text())
    assert.equal(server.networkRequests, networkRequests)
    const owner = new Author(offline.snapshot), rejection = gate()
    reopened = await connectOfficeServerPdf(owner, offlineTransport, owner.options(journal, {
      offlineInitial: offline,
      onViewRejected: () => { reopened?.dispose(); rejection.release() },
    }))
    assert.equal(reopened.state.status, 'offline')
    server.online = true
    server.revoked = true
    await Promise.all([assert.rejects(reopened.retry(), { status: 401 }), rejection.promise])
    await reopened.drained()
    server.online = false
    await assert.rejects(readOfflineOfficeServerPdf(unitId, offlineTransport, journal), { code: 'PERMISSION_DENIED', status: 403 })
  } finally {
    reopened?.dispose()
    offlineClient.dispose()
    otherClient.dispose()
  }
})

test('PDF guest and explicitly revoked grants cannot reopen from a journal', async () => {
  const { server, client, transport, journal } = await fixture()
  const guestClient = server.connect('guest-credential'), guest = new OfficeServerPdfTransport(guestClient)
  const author = new Author(), reopened = await connectOfficeServerPdf(author, guest, author.options(journal))
  try {
    await assert.rejects(readOfflineOfficeServerPdf(unitId, guest, journal), { code: 'PERMISSION_DENIED', status: 403 })
    await invalidateOfflineOfficeServerPdf(unitId, transport, journal)
    await assert.rejects(readOfflineOfficeServerPdf(unitId, transport, journal), { code: 'PERMISSION_DENIED', status: 403 })
    server.online = false
    await assert.rejects(transport.load(unitId), isPdfOfflineTransportFailure)
  } finally {
    reopened.dispose()
    await reopened.drained()
    guestClient.dispose()
    client.dispose()
  }
})

test('a write denial followed by a lost connection requires View to be verified before a cold reopen', async () => {
  const { server, client, transport, journal } = await fixture(), denied = gate()
  const author = new Author()
  const session = await connectOfficeServerPdf(author, transport, author.options(journal, {
    onState: state => { if (state.error?.status === 403) denied.release() },
  }))
  try {
    server.denyWriteAndDisconnect = true
    author.edit(90)
    await denied.promise
    await assert.rejects(readOfflineOfficeServerPdf(unitId, transport, journal), { code: 'PERMISSION_DENIED', status: 403 })
  } finally {
    session.dispose()
    await session.drained()
    client.dispose()
  }
})

test('a confirmed page change reports an unchanged native source to the author host', async () => {
  const { server, client, transport, journal } = await fixture()
  const author = new Author(), options = author.options(journal), publications: Array<boolean | undefined> = []
  const session = await connectOfficeServerPdf(author, transport, { ...options,
    applySnapshot: (snapshot, revision, signal, sameSource) => {
      publications.push(sameSource)
      return options.applySnapshot(snapshot, revision, signal)
    },
  })
  try {
    const mutations: SyncRequest['mutations'] = [{ kind: 'set', path: [{ kind: 'key', value: 'pages' },
      { kind: 'id', value: 'first-page' }, { kind: 'key', value: 'rotation' }], value: 90 }]
    const change: SyncChangeset = { protocolVersion: 1, unitId, userId: 'another-editor', clientId: 'other',
      transactionId: 'page-rotation', baseServerRevision: 0, serverRevision: 1, timestamp: 1, mutations }
    server.changes.push(change)
    const initial = server.versions[0]!
    server.versions.push({ ...initial, revision: 1, model: applySyncMutations(initial.model, mutations) })
    await session.flush()
    assert.deepEqual(publications, [true])
    assert.equal(author.snapshot.pages[0]?.rotation, 90)
  } finally {
    session.dispose()
    await session.drained()
    client.dispose()
  }
})

test('PDF encoding failures can retry the same author revision, and closing drains an accepted edit', async () => {
  const { server, client, journal } = await fixture()
  let encode: (() => Promise<void>) | undefined
  class FaultableTransport extends OfficeServerPdfTransport {
    override async encodeLocal(snapshot: PdfSnapshot, cache: OfficePdfResourceCache, signal?: AbortSignal): Promise<SyncRecord> {
      await encode?.()
      return super.encodeLocal(snapshot, cache, signal)
    }
  }
  const author = new Author(), transport = new FaultableTransport(client), failed = gate()
  const session = await connectOfficeServerPdf(author, transport, author.options(journal, {
    onState: state => { if (state.error?.code === 'OFFLINE_WRITE_FAILED') failed.release() },
  }))
  try {
    encode = async () => { encode = undefined; throw new Error('temporary resource error') }
    author.edit(90)
    assert.equal(session.state.durable, false)
    await failed.promise
    await session.flush()
    assert.equal(server.versions.length, 2)

    const started = gate(), unblocked = gate()
    encode = async () => { started.release(); await unblocked.promise }
    author.edit(180)
    await started.promise
    session.dispose()
    unblocked.release()
    await session.drained()
    const record = await journal.read(client.baseUrl, userId, unitId)
    assert.equal(record?.pending.length, 1)
    const pages = applySyncMutations(record!.confirmed.model, record!.pending[0]!.mutations).pages
    assert.ok(Array.isArray(pages))
    assert.deepEqual(pages.map(page => {
      assert.ok(page && typeof page === 'object' && !Array.isArray(page))
      assert.equal(Object.getPrototypeOf(page), null)
      return { ...page }
    }),
      [{ id: 'first-page', sourceIndex: 0, width: 240, height: 320, rotation: 180,
        links: [], removedLinks: [], annotations: [], removedAnnotations: [], formValues: [] }])
  } finally {
    session.dispose()
    client.dispose()
  }
})

test('canceling PDF export while encoding returns immediately and leaves the edit in the outbox', async () => {
  const { server, client, journal } = await fixture()
  const started = gate(), pending = gate()
  class PausedTransport extends OfficeServerPdfTransport {
    override async encodeLocal(snapshot: PdfSnapshot, cache: OfficePdfResourceCache, signal?: AbortSignal): Promise<SyncRecord> {
      if (snapshot.pages[0]?.rotation === 90) {
        started.release()
        await pending.promise
      }
      return super.encodeLocal(snapshot, cache, signal)
    }
  }
  const author = new Author(), session = await connectOfficeServerPdf(author, new PausedTransport(client), author.options(journal))
  try {
    author.edit(90)
    await started.promise
    const controller = new AbortController()
    const waiting = session.confirmExportRevision(controller.signal)
    controller.abort()
    await assert.rejects(waiting, { name: 'AbortError' })
    assert.equal(server.versions.length, 1)
    pending.release()
    assert.equal(await session.confirmExportRevision(), 1)
    assert.equal(server.changes.length, 1)
  } finally {
    pending.release()
    session.dispose()
    await session.drained()
    client.dispose()
  }
})

test('PDF download waits for accepted edits and pins the acknowledged revision across newer edits', async () => {
  const { server, client, transport, journal } = await fixture()
  const author = new Author(), session = await connectOfficeServerPdf(author, transport, author.options(journal))
  try {
    author.edit(90)
    const revision = await session.confirmExportRevision()
    assert.equal(revision, 1)
    author.edit(180)
    assert.equal(await session.confirmExportRevision(), 2)
    const copy = await transport.exportConfirmed(unitId, async snapshot =>
      new File([String(snapshot.pages[0]?.rotation)], 'copy.pdf'), { revision })
    assert.equal(await copy.text(), '90')
    const canceled = new AbortController()
    canceled.abort()
    await assert.rejects(session.confirmExportRevision(canceled.signal), { name: 'AbortError' })
    server.online = false
    author.edit(270)
    await assert.rejects(session.confirmExportRevision())
    assert.deepEqual(server.exportRequests, [1])
  } finally {
    session.dispose()
    await session.drained()
    client.dispose()
  }
})

test('PDF confirmed export captures the requested revision and rechecks permission after conversion', async () => {
  const { server, client, transport } = await fixture()
  const model = await transport.encodeLocal({ ...original, name: 'Newer report' }, {
    read: async reference => server.media.get(reference.mediaId),
    write: async (reference, blob) => { server.media.set(reference.mediaId, blob) },
  })
  server.versions.push({ ...server.versions[0]!, model, revision: 1, timestamp: 1 })
  try {
    const result = await transport.exportConfirmed(unitId, async snapshot => new File([snapshot.name], 'result.pdf'), { revision: 0 })
    assert.equal(await result.text(), 'Report')
    await assert.rejects(transport.exportConfirmed(unitId, async snapshot => {
      assert.equal(snapshot.name, 'Newer report')
      server.exportAllowed = false
      return new File([snapshot.name], 'result.pdf')
    }, { revision: 1 }), { code: 'PERMISSION_DENIED', status: 403 })
    assert.deepEqual(server.exportRequests, [0, 1])
  } finally { client.dispose() }
})

test.each(['avif', 'bmp', 'gif', 'jpeg', 'png', 'webp'] as const)('PDF %s original image resources retain MIME and bytes in confirmed and offline snapshots', async format => {
  const server = new ServerStub(), client = server.connect(), transport = new OfficeServerPdfTransport(client)
  const blob = new Blob([`${format} media-binding fixture`], { type: `image/${format}` })
  const cache: OfficePdfResourceCache = {
    read: async reference => server.media.get(reference.mediaId),
    write: async (reference, value) => { server.media.set(reference.mediaId, value) },
  }
  try {
    const snapshot = { ...original, imageAssets: [{ id: 'original-image', format, blob }] }
    const model = await transport.encodeLocal(snapshot, cache)
    const confirmed: SyncSnapshot = { protocolVersion: 1, unitId, revision: 0, timestamp: 0, model }
    const restored = await transport.hydrate(confirmed, {}, cache, true)
    assert.equal(restored.imageAssets?.[0]?.format, format)
    assert.equal(restored.imageAssets?.[0]?.blob.type, `image/${format}`)
    assert.equal(await restored.imageAssets?.[0]?.blob.text(), await blob.text())
    const asset = (model.imageAssets as Array<{ reference: { mediaId: string } }>)[0]!
    assert.ok(asset.reference.mediaId.includes(`-${format}-`))
    const bad = { ...model, imageAssets: [{ id: 'original-image', format: 'svg', reference: asset.reference }] }
    await assert.rejects(transport.hydrate({ ...confirmed, model: bad }, {}, cache, true), { code: 'PROTOCOL_INVALID' })
  } finally { client.dispose() }
})
