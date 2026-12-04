import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import { DOCUMENT_SPELLING_COMMANDS } from '../src/api/document-spelling-commands.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { DocumentSpellingPersonalDictionary, decodeDocumentSpellingDictionaryFile,
  parseDocumentSpellingDictionaryImport } from '../src/features/document/spelling/document-spelling-personal-dictionary.ts'
import { DocumentSpellingSession, EMPTY_DOCUMENT_SPELLING_STATE } from '../src/features/document/spelling/document-spelling-session.ts'

// Drafts; neither the contract suite nor browser validation runs in the implementation phase.
const entry = (word, language = '*') => ({ word, language })
const membership = (lexicon, word, language) => lexicon.has({ key: word.normalize('NFC'), language })
function memoryStorage() {
  const items = new Map()
  return { items, blocked: false, getItem(key) { return items.get(key) ?? null },
    setItem(key, value) { if (this.blocked) throw new Error('quota'); items.set(key, value) } }
}

test('personal dictionary is durable by user and namespace, preserves literal case, and deduplicates NFC', () => {
  const storage = memoryStorage(), options = { namespace: 'editor-suite', storage }
  const mira = new DocumentSpellingPersonalDictionary(options)
  assert.equal(mira.add('mira', entry('Cafe\u0301', 'fr_FR')), true)
  assert.equal(mira.add('mira', entry('Café', 'fr-FR')), false)
  assert.equal(mira.add('mira', entry('lexiquasar')), true)
  const reopened = new DocumentSpellingPersonalDictionary(options)
  const words = reopened.snapshot('mira')
  assert.deepEqual(words.view.entries, [entry('Café', 'fr-FR'), entry('lexiquasar')])
  assert.equal(membership(words, 'Café', 'fr-FR'), true)
  assert.equal(membership(words, 'café', 'fr-FR'), false)
  assert.equal(membership(words, 'Café', 'en-US'), false)
  assert.equal(membership(words, 'lexiquasar', 'en-US'), true)
  assert.equal(membership(words, 'lexiquasar', 'es-ES'), true)
  assert.deepEqual(reopened.snapshot('bob').view.entries, [])
  assert.deepEqual(new DocumentSpellingPersonalDictionary({ ...options, namespace: 'another' }).snapshot('mira').view.entries, [])
  assert.equal(reopened.remove('mira', entry('Café', 'fr-FR')), true)
  assert.deepEqual(new DocumentSpellingPersonalDictionary(options).snapshot('mira').view.entries, [entry('lexiquasar')])
})

test('imports word lists and counted dictionaries as one durable change; a malformed row or write failure saves nothing', () => {
  const storage = memoryStorage(), dictionary = new DocumentSpellingPersonalDictionary({ storage })
  const unicode = Uint8Array.of(0xff, 0xfe, 0x63, 0, 0x61, 0, 0x66, 0, 0xe9, 0, 0x0a, 0).buffer
  assert.deepEqual(parseDocumentSpellingDictionaryImport(decodeDocumentSpellingDictionaryFile(unicode), 'fr-FR'), [entry('café', 'fr-FR')])
  assert.equal(dictionary.import('alice', '\uFEFF3\r\nlexiquasar\r\nbrontoword\r\nlexiquasar\r\n', 'en-GB'), 2)
  const saved = [...storage.items], state = dictionary.snapshot('alice')
  assert.throws(() => dictionary.import('alice', '2\nnewword\nflagged/AB', 'en-GB'), /第 3 行/)
  assert.throws(() => dictionary.import('alice', '3\none\ntwo', 'en-GB'), /词条数/)
  assert.throws(() => dictionary.import('alice', 'x'.repeat(256 * 1024 + 1), '*'), /256 KiB/)
  assert.throws(() => decodeDocumentSpellingDictionaryFile(Uint8Array.of(0xc0, 0x80).buffer), /UTF-8/)
  storage.blocked = true
  assert.throws(() => dictionary.import('alice', 'thirdword', 'en-GB'), /quota/)
  assert.throws(() => dictionary.remove('alice', entry('lexiquasar', 'en-GB')), /quota/)
  assert.deepEqual([...storage.items], saved)
  assert.equal(dictionary.snapshot('alice'), state)
})

test('saving refreshes live checks, prevents in-flight Worker results from republishing, and deleting brings the word back', async () => {
  const dictionary = new DocumentSpellingPersonalDictionary({ storage: memoryStorage() }), source = createBlankDocument()
  source.blocks = [createParagraph('lexiquasar repeatedword lexiquasar')]
  let finishOld, oldSignal, userId = 'mira'
  const oldReply = new Promise(resolve => { finishOld = resolve }), calls = []
  const session = new DocumentSpellingSession({ has: () => true, async check(language, words, signal) {
    calls.push(words)
    if (calls.length === 1) { oldSignal = signal; return oldReply }
    return new Uint8Array(words.length)
  }, suggest: async () => [], dispose() {} }, user => dictionary.snapshot(user))
  const context = user => ({ unitId: source.id, userId: user, model: source, revision: 1, historyGeneration: 1,
    isCurrent: () => user === userId })
  try {
    const inFlight = session.scan(context('mira'))
    dictionary.add('mira', entry('lexiquasar'))
    session.refreshPersonalDictionary('mira')
    assert.equal(oldSignal.aborted, true)
    const current = await session.scan(context('mira'))
    assert.deepEqual(calls[1], ['repeatedword'])
    assert.deepEqual(current.issues.map(issue => issue.word), ['repeatedword'])
    finishOld(Uint8Array.of(0, 0))
    assert.equal(await inFlight, EMPTY_DOCUMENT_SPELLING_STATE)
    assert.equal(session.state, current)
    dictionary.remove('mira', entry('lexiquasar'))
    session.refreshPersonalDictionary('mira')
    assert.deepEqual((await session.scan(context('mira'))).issues.map(issue => issue.word), ['lexiquasar', 'repeatedword', 'lexiquasar'])
    dictionary.add('mira', entry('lexiquasar'))
    userId = 'bob'
    assert.equal(session.visibleState('mira'), EMPTY_DOCUMENT_SPELLING_STATE)
    const bob = await session.scan(context('bob'))
    assert.deepEqual(bob.personalDictionary.entries, [])
    assert.deepEqual(bob.issues.map(issue => issue.word), ['lexiquasar', 'repeatedword', 'lexiquasar'])
  } finally { session.dispose() }
})

test('Facade uses the same instance commands, isolates the first verified sign-in and never changes the document or history', () => {
  const documentSpelling = { personalDictionary: { storage: memoryStorage(), namespace: 'draft-workbench' } }
  const studio = new OfficeStudio({ bindServerIdentityOnFirstLogin: true, documentSpelling })
  const doc = new FDocument(studio, studio.activeDocumentId)
  const reopened = principal => new OfficeStudio({ currentUserId: principal, documentSpelling })
  const revision = doc.getModelRevision(), history = doc.getHistoryGeneration(), snapshot = doc.getSnapshot()
  let local, alice
  try {
    assert.equal(doc.addSpellingDictionaryWord(entry('profileword')), true)
    assert.deepEqual(doc.getSpellingPersonalDictionary().entries, [entry('profileword')])
    assert.equal(studio.bindAuthenticatedServerIdentity('alice'), true)
    assert.deepEqual(doc.getSpellingPersonalDictionary().entries, [])
    assert.throws(() => studio.executeCommandSync(DOCUMENT_SPELLING_COMMANDS.addDictionaryWord, {
      unitId: doc.id, expectedUserId: 'local-user', entry: entry('lateword'),
    }), /用户/)
    assert.equal(doc.importSpellingDictionary('signonword\nsignonword', 'en-US'), 1)
    assert.equal(doc.getModelRevision(), revision)
    assert.equal(doc.getHistoryGeneration(), history)
    assert.deepEqual(doc.getSnapshot(), snapshot)
    local = reopened('local-user'); alice = reopened('alice')
    assert.deepEqual(new FDocument(local, local.activeDocumentId).getSpellingPersonalDictionary().entries, [entry('profileword')])
    assert.deepEqual(new FDocument(alice, alice.activeDocumentId).getSpellingPersonalDictionary().entries, [entry('signonword', 'en-US')])
  } finally { local?.dispose(); alice?.dispose(); studio.dispose() }
})
