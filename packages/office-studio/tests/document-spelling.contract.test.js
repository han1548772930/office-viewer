import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { executeDocumentCommand } from '../src/features/document/commands/document-commands.ts'
import { createParagraph, createRun } from '../src/features/document/model/document-model.ts'
import { BUNDLED_DOCUMENT_SPELLING_LANGUAGES, documentSpellingDictionaries } from '../src/features/document/spelling/document-spelling-dictionaries.ts'
import { DEFAULT_DOCUMENT_SPELLING_OPTIONS, DocumentSpellingIgnores, documentSpellingCandidates, documentSpellingSelection,
  documentSpellingWordAt, documentSpellingWords } from '../src/features/document/spelling/document-spelling-model.ts'
import { packDocumentSpellingWords } from '../src/features/document/spelling/document-spelling-protocol.ts'
import { DocumentSpellingSession } from '../src/features/document/spelling/document-spelling-session.ts'
import { appendDocumentSpellingWaves } from '../src/features/document/rendering/document-spelling-markers.ts'

// Drafts; the WASM and Workbench editing loop are verified in the unified phase.
const NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const native = propertiesXml => ({ source: { sourceFormat: { version: 1, propertiesXml, namespaces: { q: NS } } } })
const authored = language => ({ documentProofing: { language } })
const options = DEFAULT_DOCUMENT_SPELLING_OPTIONS
const selection = (start, end) => ({ anchor: { blockId: 'p', offset: start }, focus: { blockId: 'p', offset: end } })
function fixture(...runs) {
  const model = createBlankDocument(); model.id = 'd'
  model.blocks = [{ ...createParagraph(''), id: 'p', runs: runs.map(run => typeof run === 'string' ? createRun(run) : createRun(run.text, run.patch)) }]
  return model
}
function capture(owner, model, revision, userId = 'Mira') {
  return { unitId: model.id, model, revision, userId, historyGeneration: 1,
    isCurrent: () => owner.model === model && owner.revision === revision && owner.userId === userId }
}
function deferred() { let complete; const promise = new Promise(resolve => { complete = resolve }); return { promise, complete } }

test('spelling joins styled runs, preserves original UTF-16 offsets and separates atom, hyperlink and locale boundaries', () => {
  const model = fixture('🙂 spe', { text: 'ling', patch: { bold: true } }, ' URL AB12 https://example.test/spel ',
    { text: 'li', patch: { href: 'https://example.test' } }, 'nk\ufffc', 'can', { text: '’t', patch: { italic: true } },
    ' ', { text: 'cafe\u0301', patch: { metadata: authored('fr_FR') } }, { text: 'te', patch: { metadata: authored('en-GB') } })
  const words = [...documentSpellingWords(model, options)]
  assert.deepEqual(words.map(word => [word.word, word.language]), [['speling', 'en-US'], ['li', 'en-US'], ['nk', 'en-US'], ['can’t', 'en-US'], ['cafe\u0301', 'fr-FR'], ['te', 'en-GB']])
  assert.deepEqual(documentSpellingSelection(words[0]), selection(3, 10))
  assert.equal(documentSpellingWordAt(words, { blockId: 'p', offset: 9 })?.word, 'speling')
  assert.equal(documentSpellingWordAt(words, { blockId: 'p', offset: 10 }), undefined)
  assert.equal(words.at(-2).key, 'café')
})

test('the imported docDefault, paragraph and character style cascade respect direct language and noProof', () => {
  const model = fixture('defaut ', { text: 'visibl ', patch: { metadata: native('<q:rPr><q:noProof q:val="0"/><q:lang q:val="en-GB"/></q:rPr>') } },
    { text: 'masque', patch: { metadata: native('<q:rPr><q:rStyle q:val="Char"/></q:rPr>') } },
    { text: ' aperçu', patch: { metadata: native('<q:rPr><q:rStyle q:val="Char"/><q:noProof q:val="0"/></q:rPr>') } })
  model.metadata = { source: { officeSource: { styles: { xml: `<q:styles xmlns:q="${NS}"><q:docDefaults><q:rPrDefault><q:rPr><q:lang q:val="fr-FR"/></q:rPr></q:rPrDefault></q:docDefaults><q:style q:styleId="Char"><q:rPr><q:noProof/><q:lang q:val="es-ES"/></q:rPr></q:style></q:styles>` } } } }
  assert.deepEqual([...documentSpellingWords(model, options)].map(word => [word.word, word.language]), [['defaut', 'fr-FR'], ['visibl', 'en-GB'], ['aperçu', 'es-ES']])
  model.blocks[0].metadata = native('<q:pPr><q:pStyle q:val="Protected"/></q:pPr>')
  model.metadata.source.officeSource.styles = { xml: model.metadata.source.officeSource.styles.xml.replace('</q:styles>',
    '<q:style q:type="paragraph" q:styleId="Protected"><q:rPr><q:noProof/></q:rPr></q:style></q:styles>') }
  assert.deepEqual([...documentSpellingWords(model, options)].map(word => word.word), ['visibl', 'aperçu'])
})

test('ignore once matches a range while ignore all is language-specific and suggestions are stable', () => {
  const model = fixture('speling speling ', { text: 'speling', patch: { metadata: authored('en-GB') } })
  const [first, second, british] = [...documentSpellingWords(model, options)], ignores = new DocumentSpellingIgnores()
  ignores.useRevision(1); ignores.add(first, false)
  assert.deepEqual([first, second, british].map(word => ignores.has(word)), [true, false, false])
  ignores.useRevision(2)
  assert.equal(ignores.has(first), false)
  ignores.add(second, true); ignores.useRevision(3)
  assert.deepEqual([first, second, british].map(word => ignores.has(word)), [true, true, false])
  assert.deepEqual(documentSpellingCandidates(first, ['speling', 'spelling', 'spelling', 'spell ing', 'bad\nvalue', '\ufffc word']), ['spelling', 'spell ing'])
})

test('the Worker protocol packs actual UTF-8 offsets and preserves regional dictionary distinctions', () => {
  const input = packDocumentSpellingWords(['é', '𐐷x', 'can’t'])
  assert.deepEqual([...input.offsets], [0, 2, 7, 14])
  assert.equal(new TextDecoder().decode(input.text), 'é𐐷xcan’t')
  const sources = documentSpellingDictionaries('/static/spelling', [{ language: 'en_US', aff: '/custom/en.aff', dic: '/custom/en.dic' }])
  assert.deepEqual(BUNDLED_DOCUMENT_SPELLING_LANGUAGES, ['en-US', 'en-GB', 'fr-FR', 'es-ES'])
  assert.equal(sources.get('en')?.aff, '/custom/en.aff')
  assert.equal(sources.get('en-GB')?.aff, '/static/spelling/en_GB/en_GB.aff')
  assert.equal(sources.has('en-CA'), false)
})

test('an old document result and an old suggestion cannot publish after a model or user switch', async () => {
  const checks = [], suggestions = [], lexicon = {
    has: language => language === 'en-US',
    check: (language, words, signal) => { const job = deferred(); checks.push({ ...job, language, words, signal }); return job.promise },
    suggest: (language, word, signal) => { const job = deferred(); suggestions.push({ ...job, language, word, signal }); return job.promise }, dispose() {},
  }
  const owner = { model: fixture('speling'), revision: 1, userId: 'Mira' }, session = new DocumentSpellingSession(lexicon)
  try {
    const old = session.scan(capture(owner, owner.model, 1))
    owner.model = fixture('anothr'); owner.revision++
    const current = capture(owner, owner.model, 2)
    const fresh = session.scan(current)
    assert.equal(checks[0].signal.aborted, true); checks[1].complete(Uint8Array.of(0))
    assert.deepEqual((await fresh).issues.map(issue => issue.word), ['anothr'])
    checks[0].complete(Uint8Array.of(0)); assert.equal((await old).status, 'idle')
    const previousIssue = session.state.issues[0]
    const pending = session.suggestions(current, previousIssue.id)
    session.ignore(current, previousIssue.id, true)
    owner.userId = 'Alix'
    assert.deepEqual(session.visibleState('Alix').issues, [], 'a new user cannot see the prior session before its first scan')
    const switched = session.scan(capture(owner, owner.model, 2, 'Alix'))
    assert.equal(suggestions[0].signal.aborted, true); suggestions[0].complete(['another']); checks[2].complete(Uint8Array.of(0))
    assert.deepEqual(await pending, [])
    assert.deepEqual((await switched).issues.map(issue => issue.word), ['anothr'])
    assert.throws(() => session.requireIssue(current, previousIssue.id), /更改/)
  } finally { session.dispose() }
})

test('uninstalled language and restricted paragraph produce no false spelling marks', async () => {
  const model = fixture('private'); model.blocks[0].id = 'secret'
  model.blocks.push({ ...createParagraph(''), id: 'public', runs: [createRun('guten', { metadata: authored('de-DE') })] })
  const owner = { model, revision: 1, userId: 'Mira' }, session = new DocumentSpellingSession({ has: language => language === 'en-US',
    check() { throw new Error('restricted text must not reach a Worker') }, suggest() { throw new Error('unexpected suggestion') }, dispose() {} })
  try {
    const result = await session.scan({ ...capture(owner, model, 1), canView: (_, target) => target.blockId !== 'secret' })
    assert.deepEqual(result.issues, []); assert.deepEqual(result.failedLanguages, []); assert.deepEqual(result.missingLanguages, ['de-DE'])
  } finally { session.dispose() }
})

test('all-story checking finds the linked header source once, respects story permissions and actions retain their host', async () => {
  const model = fixture('mispelt')
  const breakBlock = { ...createParagraph(''), id: 'second', type: 'sectionBreak', runs: [] }
  model.blocks.push(breakBlock)
  const content = (id, text) => { const block = { ...createParagraph(text), id }; return { blocks: [block], runs: block.runs,
    paragraphs: [{ startOffset: 0, endOffset: text.length, style: block.style }] } }
  const empty = { header: '', footer: '', firstPageHeader: '', firstPageFooter: '', evenPageHeader: '', evenPageFooter: '',
    differentFirstPage: false, differentOddEven: false, linkToPrevious: false }
  model.sectionHeaderFooters = { first: { ...empty, header: 'mispelt', storyContent: { header: content('header', 'mispelt') } },
    second: { ...empty, linkToPrevious: true } }
  model.footnotes = { note: { id: 'note', text: 'privateword', referenceBlockId: 'p', referenceRunId: model.blocks[0].runs[0].id,
    content: content('footnote-content', 'privateword') } }
  model.endnotes = { end: { id: 'end', text: 'endword', referenceBlockId: 'p', referenceRunId: model.blocks[0].runs[0].id,
    content: content('endnote-content', 'endword') } }
  const owner = { model, revision: 1, userId: 'Mira' }, base = capture(owner, model, 1)
  const context = { ...base, scope: 'all', canView: (_model, target) => target.blockId !== 'footnote-content' }
  const scanned = []
  const session = new DocumentSpellingSession({ has: () => true, async check(_language, words) { scanned.push(...words); return new Uint8Array(words.length) },
    suggest: async () => ['misspelt'], dispose() {} })
  try {
    const state = await session.scan(context)
    assert.equal(state.scope, 'all')
    assert.deepEqual(scanned, ['mispelt', 'endword'])
    assert.deepEqual(state.issues.map(word => [word.target.blockId, word.host?.kind]), [['p', undefined], ['header', 'story'], ['endnote-content', 'note']])
    const header = state.issues[1], inHeader = { ...base, host: header.host }
    await assert.rejects(session.suggestions(base, header.id), /失效/)
    assert.deepEqual(await session.suggestions(inHeader, header.id), ['misspelt'])
    assert.equal(session.ignore(inHeader, header.id, false), true)
    assert.deepEqual(session.state.issues.map(word => word.target.blockId), ['p', 'endnote-content'])
    assert.deepEqual((await session.scan(inHeader)).issues, []) // explicit current-story scan preserves its own ignore
  } finally { session.dispose() }
})

test('adjacent visible glyph pieces share a wave; visual gaps and page clipping are preserved', () => {
  const commands = [], clip = { x: 2, y: 0, width: 25, height: 20 }
  appendDocumentSpellingWaves(commands, [{ from: 4, to: 8, baseline: 15 }, { from: 0, to: 4, baseline: 15 }, { from: 12, to: 18, baseline: 15 }], clip, 1, '#ff0000')
  assert.equal(commands.length, 2)
  assert.equal(Math.min(...commands[0].points.map(point => point.x)), 2)
  assert.equal(Math.max(...commands[0].points.map(point => point.x)), 8)
  assert.equal(Math.min(...commands[1].points.map(point => point.x)), 12)
})

test('setting proofing language edits only the chosen range and keeps rich text and imported provenance', () => {
  const metadata = { ...native('<q:rPr><q:lang q:val="en-US"/></q:rPr>'), link: { target: 'https://example.test' } }
  const model = fixture({ text: 'alpha speling omega', patch: { bold: true, metadata } })
  const chosen = selection(6, 13)
  assert.deepEqual(executeDocumentCommand(model, chosen, { id: 'doc.command.set-proofing-language', proofing: { language: 'fr_FR' } }), chosen)
  assert.deepEqual(model.blocks[0].runs.map(run => [run.text, run.bold, run.metadata?.documentProofing?.language]),
    [['alpha ', true, undefined], ['speling', true, 'fr-FR'], [' omega', true, undefined]])
  assert.deepEqual(model.blocks[0].runs[1].metadata.source, metadata.source)
  assert.deepEqual([...documentSpellingWords(model, options)].map(word => [word.word, word.language]), [['alpha', 'en-US'], ['speling', 'fr-FR'], ['omega', 'en-US']])
  assert.throws(() => executeDocumentCommand(model, selection(6, 6), { id: 'doc.command.set-proofing-language', proofing: { language: 'es-ES' } }), /选择/)
})
