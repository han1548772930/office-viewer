import assert from 'node:assert/strict'
import { afterEach, test, vi } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { OfficePresenceSession } from '../src/features/collaboration/office-presence-session.ts'
import { appendOfficePresenceLabel, officePresenceColor } from '../src/features/collaboration/office-presence-style.ts'
import { decodeOfficePresenceMember } from '../src/features/collaboration/office-presence-value.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { sceneFromDocument } from '../src/features/document/rendering/document-scene.ts'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { appendSheetPresence } from '../src/rendering/spreadsheet/presence.ts'

const presence = (position, revision = 5) => ({ version: 1, revision, ...(position ? { position } : {}) })
const peer = (value, unitId = 'unit', overrides = {}) => ({ unitId, userId: 'remote-user', clientId: 'remote-tab', displayName: '远端成员', expiresAt: 30_000, value, ...overrides })
const sheet = (range = { startRow: 0, endRow: 3, startCol: 0, endCol: 3 }, sheetId = 'sheet') => ({ kind: 'sheet', sheetId, range })

afterEach(() => vi.useRealTimers())

test('remote cursor labels keep stable colors across arrival orders and readable text on every palette entry', () => {
  const ids = ['a', 'b', 'c', 'd', 'e', 'f', '编辑者', '👩‍💻']
  const palette = members => Object.fromEntries(members.map(id => [id, officePresenceColor(id)]))
  const colors = palette(ids)
  assert.deepEqual(palette([...ids].reverse()), colors)
  const luminance = hex => {
    const [r, g, b] = hex.slice(1).match(/../g).map(pair => Number.parseInt(pair, 16) / 255)
      .map(c => c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b
  }
  for (const [id, color] of Object.entries(colors)) {
    const commands = []
    appendOfficePresenceLabel(commands, id, color, { x: 10, y: 20 }, { x: 0, y: 0, width: 400, height: 300 })
    const [background, label] = commands
    assert.equal(background.fill, color)
    const [dark, light] = [background.fill, label.color].map(luminance).sort((a, b) => a - b)
    assert.ok((light + 0.05) / (dark + 0.05) >= 4.5, color)
  }
})

test('decodes bounded positions while preserving the authenticated member on a malformed or unrecognized payload', () => {
  assert.deepEqual(decodeOfficePresenceMember(peer(presence(sheet())), 'unit').value.position, sheet())
  const forged = peer({ ...presence(sheet({ startRow: 3, endRow: 1, startCol: 0, endCol: 0 })), displayName: 'forged' })
  const result = decodeOfficePresenceMember(forged, 'unit')
  assert.equal(result.displayName, '远端成员')
  assert.equal(result.value, undefined)
  assert.throws(() => decodeOfficePresenceMember(forged, 'another-unit'), { code: 'PROTOCOL_INVALID' })
})

test('coalesces updates, refreshes a heartbeat without redrawing, and expires peers using service time', async () => {
  vi.useFakeTimers()
  vi.setSystemTime(1_000_000)
  const writes = [], removed = [], observed = []
  const transport = {
    setPresence: async (unitId, clientId, value) => { writes.push({ unitId, clientId, value }) },
    removePresence: async (unitId, clientId) => { removed.push({ unitId, clientId }) },
    presence: async () => ({
      serverTime: 5_000,
      members: [peer(presence(sheet()), 'unit', { userId: 'local', clientId: writes[0].clientId, expiresAt: 35_000 }),
        peer(presence(sheet()), 'unit', { expiresAt: 5_800 })],
    }),
  }
  const session = new OfficePresenceSession(transport, 'unit', 'local', members => observed.push(members))
  try {
    session.update(presence(sheet()))
    session.update(presence(sheet({ startRow: 2, endRow: 3, startCol: 2, endCol: 3 })))
    await vi.advanceTimersByTimeAsync(251)
    assert.equal(writes.length, 1)
    assert.equal(writes[0].value.position.range.startRow, 2)
    assert.deepEqual(observed.map(list => list.map(member => member.userId)), [['remote-user']])
    session.refresh()
    session.refresh()
    await vi.advanceTimersByTimeAsync(251)
    assert.equal(observed.length, 1)
    await vi.advanceTimersByTimeAsync(10_000)
    assert.equal(writes.length, 2)
    assert.deepEqual(observed.at(-1), [])
    assert.deepEqual(removed, [])
  } finally { await session.close() }
  assert.deepEqual(removed, [{ unitId: 'unit', clientId: writes[0].clientId }])
})

test('disconnect serializes departure after an in-flight presence update', async () => {
  vi.useFakeTimers()
  const writes = [], pending = Promise.withResolvers()
  const session = new OfficePresenceSession({
    setPresence: (_unit, id) => { writes.push(['put', id]); return pending.promise },
    removePresence: async (_unit, id) => { writes.push(['delete', id]) },
    presence: async () => ({ serverTime: 0, members: [] }),
  }, 'unit', 'local', () => {})
  session.update(presence())
  await vi.advanceTimersByTimeAsync(150)
  const closing = session.close()
  assert.equal(writes.length, 1)
  pending.resolve()
  await closing
  assert.deepEqual(writes.map(([kind]) => kind), ['put', 'delete'])
  assert.equal(writes[0][1], writes[1][1])
})

test('draws the remote sheet range in applicable frozen panes without exposing denied ranges', () => {
  const geometry = new SpreadsheetGeometry({ id: 'sheet', name: 'Sheet', rowCount: 20, columnCount: 20, cells: {}, rowHeights: {}, columnWidths: {},
    hiddenRows: [], hiddenColumns: [], merges: [], freeze: { rows: 1, columns: 1 } })
  const viewport = { width: 490, height: 320, scrollLeft: 0, scrollTop: 0, zoom: 1 }
  const allowed = peer(presence(sheet())), foreign = peer(presence(sheet(undefined, 'another')), 'unit', { displayName: 'Foreign' })
  const commands = []
  appendSheetPresence(commands, geometry, viewport, [allowed, foreign], () => true)
  const lines = commands.filter(command => command.kind === 'line')
  assert.ok(new Set(lines.map(command => JSON.stringify(command.clip))).size > 1)
  assert.ok(lines.every(command => command.pixelSnap))
  assert.deepEqual(commands.filter(command => command.kind === 'text').map(command => command.text), [allowed.displayName])
  const denied = []
  appendSheetPresence(denied, geometry, viewport, [allowed], () => false)
  assert.deepEqual(denied, [])
})

test('draws remote document carets only on visible live content and respects paragraph permissions', () => {
  const model = createBlankDocument()
  model.id = 'unit'
  const paragraph = { ...createParagraph('Some content'), id: 'p' }
  model.blocks = [paragraph]
  model.permissionRules = [{ id: 'private', scope: 'paragraph', targetId: 'p', userIds: ['reader'], effect: 'deny', action: 'view' }]
  const layout = layoutDocument(model, { measure: text => [...text].length * 8 })
  const selection = { anchor: { blockId: 'p', offset: 1 }, focus: { blockId: 'p', offset: 4 } }
  const member = peer(presence({ kind: 'document', location: { kind: 'body', selection } }))
  const viewport = { width: 800, height: 900, scrollTop: 0, scrollLeft: 0, zoom: 100 }
  const options = { selection, focused: false, caretVisible: false, composing: false, images: new Map(), remotePresence: [member] }
  const hasName = options => sceneFromDocument(model, layout, viewport, options).commands.some(command => command.kind === 'text' && command.text === member.displayName)
  assert.equal(hasName(options), true)
  const caret = sceneFromDocument(model, layout, viewport, options).commands.find(command => command.kind === 'line' && command.pixelSnap)
  assert.ok(caret?.clip)
  assert.equal(caret.x1, caret.x2); assert.equal(caret.width, 2)
  assert.equal(hasName({ ...options, printing: true }), false)
  assert.equal(hasName({ ...options, permission: { documentId: 'unit', userId: 'reader' } }), false)
})
