import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createRun } from '../src/features/document/model/document-model.ts'
import { DEFAULT_DOCUMENT_SPELLING_OPTIONS, DocumentSpellingIgnores, validDocumentProofingReplacement } from '../src/features/document/spelling/document-spelling-model.ts'
import { documentGrammarSegments, documentGrammarSegmentsAcrossStories } from '../src/features/document/spelling/document-grammar-segments.ts'
import { DocumentSpellingSession } from '../src/features/document/spelling/document-spelling-session.ts'
import { DocumentSpellingWorker } from '../src/features/document/spelling/document-spelling-worker-client.ts'
import { readDocumentGrammarReply } from '../src/features/document/spelling/document-grammar-protocol.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

// Drafts for the unified verification phase. Rust/WASM engine behavior has separate real-engine cases.
function model(...runs) {
  return { ...createBlankDocument(), id: 'grammar-doc', blocks: [{ ...createParagraph(''), id: 'p',
    runs: runs.map(value => typeof value === 'string' ? createRun(value) : value) }] }
}
const grammarResult = (issues = [], truncated = false) => ({ engine: 'harper-core/3.0.0', issues, truncated })
const diagnostic = (start = 0, end = 4, ruleId = 'RepeatedWords') => ({ start, end, ruleId, category: 'Repetition', message: 'Repeated word', replacements: [''], priority: 128 })
const capture = source => ({ unitId: source.id, model: source, revision: 1, historyGeneration: 1, userId: 'writer', isCurrent: () => true })

test('grammar joins styling, retains authored offsets, and separates no-proof, atom, hyperlink and script languages', () => {
  const source = model('🙂 This ', createRun('is', { bold: true }), ' the the example.',
    createRun('hidden', { metadata: { documentProofing: { noProof: true } } }), 'Visible.',
    createRun('\ufffc', { metadata: { noteReference: { noteId: 'n' } } }), 'English 中文 English')
  const segments = [...documentGrammarSegments(source, DEFAULT_DOCUMENT_SPELLING_OPTIONS)]
  assert.equal(segments[0].text, '🙂 This is the the example.')
  assert.equal(segments[1].start, segments[0].text.length + 'hidden'.length)
  assert.equal(segments.some(part => part.text.includes('hidden')), false)
  assert.deepEqual(segments.slice(-3).map(part => part.language), ['en-US', 'und', 'en-US'])
  assert.equal([...documentGrammarSegments(source, DEFAULT_DOCUMENT_SPELLING_OPTIONS, undefined, () => false)].length, 0)
})

test('long paragraphs split only at whole sentences while an oversized single sentence stays explicitly unexamined', () => {
  const source = model('This is a sentence. '.repeat(1600))
  const segments = [...documentGrammarSegments(source, DEFAULT_DOCUMENT_SPELLING_OPTIONS)]
  assert.ok(segments.length > 1)
  assert.equal(segments.map(part => part.text).join(''), source.blocks[0].runs[0].text)
  assert.ok(segments.every(part => part.text.length <= 16384 && !part.oversized))
  const oversized = [...documentGrammarSegments(model('word '.repeat(4000)), DEFAULT_DOCUMENT_SPELLING_OPTIONS)]
  assert.equal(oversized[0].oversized, true)
})

test('auxiliary stories keep separate targets and permission-filtered text never reaches grammar', () => {
  const source = model('Body.')
  const header = { ...createParagraph('Header grammar.'), id: 'header' }
  source.sectionHeaderFooters = { first: { header: 'Header grammar.', footer: '', firstPageHeader: '', firstPageFooter: '', evenPageHeader: '', evenPageFooter: '',
    differentFirstPage: false, differentOddEven: false, linkToPrevious: false,
    storyContent: { header: { blocks: [header], runs: header.runs, paragraphs: [{ startOffset: 0, endOffset: 15, style: header.style }] } } } }
  const all = [...documentGrammarSegmentsAcrossStories(source, DEFAULT_DOCUMENT_SPELLING_OPTIONS)]
  assert.deepEqual(all.map(part => [part.target.blockId, part.host?.kind]), [['p', undefined], ['header', 'story']])
  const allowed = [...documentGrammarSegmentsAcrossStories(source, DEFAULT_DOCUMENT_SPELLING_OPTIONS, (_, target) => target.blockId !== 'header')]
  assert.equal(allowed.length, 1)
})

test('grammar suggestions retain deletions, ignore-all is language/rule specific and personal words cannot hide rules', async () => {
  const source = model('this this'), context = capture(source), calls = []
  const lexicon = { has: () => true, check: async (_, words) => new Uint8Array(words.length).fill(1), suggest() { throw new Error('not a dictionary suggestion') }, dispose() {},
    grammar: async (language, text, snapshot) => { calls.push({ language, text, snapshot }); return grammarResult([diagnostic(0, 9)]) } }
  const session = new DocumentSpellingSession(lexicon, () => ({ view: {}, has: () => true }))
  try {
    const state = await session.scan(context), issue = state.issues[0]
    assert.equal(issue.kind, 'grammar'); assert.deepEqual(await session.suggestions(context, issue.id), [''])
    assert.equal(validDocumentProofingReplacement(issue, ''), true)
    assert.equal(validDocumentProofingReplacement({ ...issue, kind: 'spelling' }, ''), false)
    assert.equal(validDocumentProofingReplacement(issue, '\ufffc'), false)
    assert.equal(state.grammar.checkedSegments, 1)
    assert.deepEqual(calls[0].snapshot, { unitId: source.id, revision: 1 })
    const ignores = new DocumentSpellingIgnores(); ignores.add(issue, true)
    assert.equal(ignores.has({ ...issue, start: 20, end: 29, word: 'another another', key: 'another another' }), true)
    assert.equal(ignores.has({ ...issue, language: 'en-GB' }), false)
    assert.equal(ignores.has({ ...issue, ruleId: 'Punctuation' }), false)
    assert.deepEqual(ignores.grammarExclusions({ ...issue, start: 0, end: 9 }).rules, ['RepeatedWords'])
    const once = new DocumentSpellingIgnores(); once.useRevision(1); once.add(issue, false)
    assert.deepEqual(once.grammarExclusions({ ...issue, start: 0, end: 9 }).ranges, [{ start: 0, end: 9, ruleId: 'RepeatedWords' }])
    once.useRevision(2); assert.deepEqual(once.grammarExclusions({ ...issue, start: 0, end: 9 }).ranges, [])
    session.ignore(context, issue.id, true); assert.equal(session.state.issues.length, 0)
  } finally { session.dispose() }
})

test('unsupported grammar, long sentences and stale results are not presented as completed checks', async () => {
  const source = model(createRun('Bonjour.', { metadata: { documentProofing: { language: 'fr-FR' } } }), ' ' + 'word '.repeat(4000))
  const session = new DocumentSpellingSession({ has: () => true, check: async (_, words) => new Uint8Array(words.length).fill(1), suggest: async () => [],
    grammar: async () => grammarResult(), dispose() {} })
  try {
    const result = await session.scan(capture(source))
    assert.deepEqual(result.grammar.unsupportedLanguages, ['fr-FR']); assert.equal(result.grammar.skippedSegments, 1)
  } finally { session.dispose() }
  let complete, live = true
  const stale = new DocumentSpellingSession({ has: () => true, check: async (_, words) => new Uint8Array(words.length).fill(1), suggest: async () => [],
    grammar: () => new Promise(resolve => { complete = resolve }), dispose() {} })
  const current = { ...capture(model('this this')), isCurrent: () => live }, promise = stale.scan(current)
  while (!complete) await new Promise(resolve => setTimeout(resolve, 0))
  live = false; stale.pause(); complete(grammarResult([diagnostic(0, 9)]))
  assert.equal((await promise).status, 'idle'); assert.deepEqual(stale.state.issues, []); stale.dispose()
})

test('cancelling synchronous grammar terminates the Worker and old replies cannot enter a new owner', async () => {
  const workers = [], worker = new DocumentSpellingWorker({ dictionaries: [], workerFactory: () => {
    const value = { terminated: false, jobs: [], postMessage(job) { this.jobs.push(job) }, terminate() { this.terminated = true } }; workers.push(value); return value
  } })
  try {
    const signal = new AbortController(), first = worker.grammar('en-US', 'this this', { unitId: 'd', revision: 1 }, signal.signal)
    const rejected = assert.rejects(first, error => error.name === 'AbortError')
    signal.abort(); await rejected; assert.equal(workers[0].terminated, true)
    const second = worker.grammar('en-US', 'Valid text.', { unitId: 'd', revision: 2 })
    const job = workers[1].jobs[0]
    workers[0].onmessage?.({ data: { type: 'grammar', id: job.id, language: 'en-US', result: grammarResult([diagnostic()]) } })
    workers[1].onmessage({ data: { type: 'grammar', id: job.id, language: 'en-US', context: job.context, result: grammarResult(), metrics: {} } })
    assert.deepEqual((await second).issues, [])
  } finally { worker.dispose() }
})

test('typed grammar results reject stale context and a range outside the authored source', () => {
  const context = createWasmTaskControl('documentGrammar', 'g', 'd', 4)
  assert.throws(() => readDocumentGrammarReply({ context: { ...context, baseRevision: 3 }, result: grammarResult() }, context, 9))
  assert.throws(() => readDocumentGrammarReply({ context, result: grammarResult([diagnostic(0, 10)]) }, context, 9))
})


test('a retired spelling transport settles cancellation and releases its peers without throwing from AbortSignal', async () => {
  const workers = [], lexicon = new DocumentSpellingWorker({ workerFactory: () => {
    const worker = { retired: false, terminated: false, jobs: [],
      postMessage(job) { if (this.retired) throw new Error('worker owner replaced'); this.jobs.push(job) },
      terminate() { this.terminated = true },
    }
    workers.push(worker); return worker
  } })
  try {
    const controller = new AbortController()
    const first = lexicon.check('en-US', ['first'], controller.signal)
    const peer = lexicon.suggest('en-US', 'peer')
    const aborted = assert.rejects(first, error => error.name === 'AbortError')
    const retired = assert.rejects(peer, /worker owner replaced/)
    workers[0].retired = true
    assert.doesNotThrow(() => controller.abort())
    await Promise.all([aborted, retired])
    assert.equal(workers[0].terminated, true)
    const current = lexicon.check('en-US', ['current'])
    const job = workers[1].jobs[0]
    workers[1].onmessage({ data: { type: 'checked', id: job.id, language: 'en-US', flags: new Uint8Array([1]), metrics: {} } })
    assert.deepEqual(await current, new Uint8Array([1]))
  } finally { lexicon.dispose() }
})
