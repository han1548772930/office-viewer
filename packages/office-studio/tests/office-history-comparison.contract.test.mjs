import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument, createBlankWorkbook } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { decodeOfficeHistoryDifference } from '../src/features/history/office-history-diff.ts'
import { prepareOfficeHistoryQuery } from '../src/features/history/office-history-query.ts'
import { OfficeHistorySession } from '../src/features/history/office-history-session.ts'
import { compareOfficeHistoryText, historyTextHighlights } from '../src/features/history/office-history-text.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { OfficeServerPlugin } from '../src/features/collaboration/office-server-plugin.ts'
import { OfficeServerError } from '../src/features/collaboration/office-server-protocol.ts'

const difference = (changes, extra = {}) => decodeOfficeHistoryDifference({
  protocolVersion: 1, kind: 'revisionDiff', unitId: 'unit', fromRevision: 1, sourceRevision: 2, changes, ...extra,
})

test('queries comparison rows within the selected worksheet, including removed sheets and translated coordinates', () => {
  const before = createBlankWorkbook()
  const after = createBlankWorkbook()
  before.sheets = [{ ...before.sheets[0], id: 'safe/name', name: '旧表' }, { ...before.sheets[0], id: 'deleted', name: '旧清单' }]
  after.sheets = [{ ...after.sheets[0], id: 'safe/name', name: '新表' }, { ...after.sheets[0], id: 'another', name: '新清单' }]
  const result = prepareOfficeHistoryQuery(difference([
    { kind: 'content', path: '/sheets/@safe~1name/cells/4:2/value', beforePath: '/sheets/@safe~1name/cells/3:2/value', before: 'Original', after: 'Replacement' },
    { kind: 'removed', path: '/sheets/@deleted', before: { id: 'deleted' } },
    { kind: 'added', path: '/sheets/@another', after: { id: 'another' } },
    { kind: 'format', path: '/sheets/@safe~1name/cells/4:2/style/font', after: { family: 'Inter' } },
  ]), before, after)
  assert.deepEqual(result.scopes.map(scope => scope.sheetId), ['safe/name', 'deleted', 'another'])
  const filtered = result.query({ sheetId: 'safe/name', search: 'original', kind: 'content' })
  assert.equal(filtered.total, 1)
  assert.equal(filtered.items[0].before.label, '旧表!C4')
  assert.equal(filtered.items[0].after.label, '新表!C5')
  assert.equal(result.query({ sheetId: 'deleted' }).items[0].after, undefined)
  assert.equal(result.query({ sheetId: 'safe/name', offset: 1, limit: 1 }).items[0].before, undefined)
  assert.throws(() => result.query({ limit: 0 }), RangeError)
})

test('uses valid UTF-16 boundaries for text edits and scroll targets for removed non-text blocks', () => {
  const before = createBlankDocument(), after = createBlankDocument()
  const paragraph = (text) => {
    const block = { ...createParagraph(text), id: 'paragraph' }
    return { ...block, runs: [{ ...block.runs[0], id: 'run' }] }
  }
  before.blocks = [paragraph('a😀b'), { ...createParagraph(''), type: 'divider', id: 'divider', runs: [] }]
  after.blocks = [paragraph('a😃b')]
  const result = prepareOfficeHistoryQuery(difference([
    { kind: 'content', path: '/blocks/@paragraph/runs/@run/text', before: 'a😀b', after: 'a😃b' },
    { kind: 'removed', path: '/blocks/@divider', before: { id: 'divider' } },
  ]), before, after)
  assert.deepEqual(result.item(0).before.selection, { anchor: { blockId: 'paragraph', offset: 1 }, focus: { blockId: 'paragraph', offset: 3 } })
  assert.equal(result.item(1).before.blockId, 'divider')
  assert.equal(result.item(1).after, undefined)
})

test('preserves prior comparison results and validates optional alignment diagnostics', () => {
  assert.equal(difference([]).axisIdentityFallback, false)
  assert.equal(difference([], { axisIdentityFallback: true }).axisIdentityFallback, true)
  assert.throws(() => difference([], { axisIdentityFallback: 'yes' }), { code: 'PROTOCOL_INVALID' })
  assert.throws(() => difference([{ kind: 'added', path: '/name', beforePath: '/other', after: 'one' }]), { code: 'PROTOCOL_INVALID' })
})

test('highlights separated UTF-16 text changes and preserves the full text on both sides', () => {
  const before = 'Start 😀 / same / 東 end', after = 'Start 😃 / same / 西 end'
  const result = compareOfficeHistoryText(before, after)
  assert.equal(result.before.map(item => item.text).join(''), before)
  assert.equal(result.after.map(item => item.text).join(''), after)
  assert.deepEqual(result.before.filter(item => item.kind === 'delete').map(item => item.text), ['😀', '東'])
  assert.deepEqual(historyTextHighlights(result.after, 5), [
    { start: 11, end: 13 }, { start: 23, end: 24 },
  ])
  const large = compareOfficeHistoryText('a' + '甲'.repeat(200) + 'b', 'a' + '乙'.repeat(200) + 'b')
  assert.deepEqual(large.after.map(item => item.kind), ['equal', 'insert', 'equal'])
})

test('cancels the job owned by a closed preview and keeps existing persistent jobs available', async () => {
  const snapshot = async (unitId, revision) => ({ unitId, revision, model: { kind: 'document' } })
  const job = { jobId: 'job', unitId: 'unit', sourceRevision: 2, kind: { kind: 'revisionDiff', fromRevision: 1 }, status: 'running' }
  const cancelled = []
  const client = { snapshot, createJob: async () => job, job: async () => job,
    cancelJob: async (_, jobId) => { cancelled.push(jobId) } }
  for (const request of [{}, { jobId: 'job' }]) {
    const session = new OfficeHistorySession(client)
    await assert.rejects(session.open({ unitId: 'unit', fromRevision: 1, sourceRevision: 2, ...request }, {
      onProgress: progress => { if (progress.stage === 'comparing') session.cancel() },
    }), { name: 'AbortError' })
    session.dispose()
  }
  assert.deepEqual(cancelled, ['job'], 'only the preview that created the job cancels it, exactly once')
})

test('retries restoration with the same request identity when its confirmation was lost', async () => {
  const studio = new OfficeStudio()
  const plugin = new OfficeServerPlugin(studio, { baseUrl: 'https://office.example.test', token: () => 'fixture' })
  const state = { status: 'ready', pendingCount: 0, serverRevision: 5 }
  const session = { state, flush: async () => {}, synchronize: async () => {} }
  const requests = []
  plugin.session = () => session
  plugin.refresh = async () => {}
  plugin.client.restore = async (unitId, request) => {
    requests.push({ ...request })
    if (requests.length === 1) {
      state.serverRevision = 6
      throw new OfficeServerError('NETWORK_ERROR', 'lost acknowledgement', 0, true)
    }
    return { unitId, transactionId: request.requestId, clientId: request.clientId, baseServerRevision: 5, serverRevision: 6 }
  }
  try {
    await assert.rejects(plugin.restore('unit', 1), { code: 'NETWORK_ERROR' })
    await plugin.restore('unit', 1)
    assert.deepEqual(requests[0], requests[1])
    assert.equal(requests[1].baseServerRevision, 5)
  } finally {
    plugin.dispose()
    studio.dispose()
  }
})
