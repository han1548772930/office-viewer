import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createSheetReplacePatches, findSheetMatches, nextSheetMatchIndex, sheetFindIndexReader } from '../src/features/sheet-find-replace/sheet-find-replace.ts'
import { querySheetFindMatches, prepareSheetFindReplacements } from '../src/features/sheet-find-replace/sheet-find-query.ts'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { applyExcelWorkbookView, toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'

const sheet = (id, cells, overrides = {}) => ({ id, name: id, cells, rowCount: 20, columnCount: 10, ...overrides })
const query = (overrides = {}) => ({
  text: 'alpha', replacement: 'beta', findBy: 'value', direction: 'row', scope: 'sheet', caseSensitive: false, wholeCell: false,
  ...overrides,
})

test('find supports value and formula modes, whole-cell matching, hidden sheets, and workbook scope', () => {
  const sheets = [
    sheet('active', {
      A1: { value: 'Alpha beta', rawValue: 'Alpha beta' },
      B1: { value: '', formula: '=ALPHA+1', cachedValue: 'Alpha result', rawValue: 'Alpha result' },
      C1: { value: 'alphabet', rawValue: 'alphabet' },
    }),
    sheet('hidden', { A1: { value: 'alpha' } }, { visible: false }),
    sheet('other', { A1: { value: 'alpha' }, A2: { value: 'alpha' } }, { filteredRows: [1] }),
  ]

  assert.deepEqual(findSheetMatches(sheets, 'active', query()).map(match => [match.key, match.replaceable]), [
    ['A1', true], ['B1', false], ['C1', true],
  ])
  assert.deepEqual(findSheetMatches(sheets, 'active', query({ wholeCell: true })).map(match => match.key), [])
  assert.deepEqual(findSheetMatches(sheets, 'active', query({ findBy: 'formula', text: 'alpha' })).map(match => [match.key, match.replaceable]), [['B1', true]])
  assert.deepEqual(findSheetMatches(sheets, 'active', query({ scope: 'workbook' })).map(match => [match.sheetId, match.key]), [
    ['active', 'A1'], ['active', 'B1'], ['active', 'C1'], ['other', 'A1'],
  ])
})

test('find direction and selected-range scope produce stable match order', () => {
  const source = sheet('active', {
    A1: { value: 'alpha' }, B1: { value: 'alpha' }, A2: { value: 'alpha' }, B2: { value: 'alpha' }, C3: { value: 'alpha' },
  })
  const selected = [{ startRow: 1, endRow: 2, startColumn: 0, endColumn: 1 }]
  assert.deepEqual(findSheetMatches([source], 'active', query(), selected).map(match => match.key), ['A2', 'B2'])
  const oneCellSelection = [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }]
  assert.deepEqual(findSheetMatches([source], 'active', query(), oneCellSelection).map(match => match.key), ['A1', 'B1', 'A2', 'B2', 'C3'])
  assert.deepEqual(findSheetMatches([source], 'active', query(), oneCellSelection, true).map(match => match.key), ['A1'])
  assert.deepEqual(findSheetMatches([source], 'active', query(), [], true), [])
  assert.deepEqual(findSheetMatches([source], 'active', query({ direction: 'column' })).map(match => match.key), ['A1', 'A2', 'B1', 'B2', 'C3'])
  const matches = findSheetMatches([source], 'active', query())
  assert.equal(nextSheetMatchIndex(matches, 'active', 'B1', 1), 2)
  assert.equal(nextSheetMatchIndex(matches, 'active', 'A1', -1), matches.length - 1)
  assert.equal(nextSheetMatchIndex(matches, 'missing', 'A1', -1), matches.length - 1)
})

test('replacement preserves formulas as formulas and does not replace cached formula results in value mode', () => {
  const source = sheet('active', {
    A1: { value: 'Alpha alpha', rawValue: 'Alpha alpha' },
    B1: { value: '', formula: '=ALPHA+1', cachedValue: 'Alpha result', rawValue: 'Alpha result' },
  })
  const matches = findSheetMatches([source], 'active', query())
  assert.deepEqual(createSheetReplacePatches([source], matches, query(), true, -1).map(patch => [patch.key, patch.cell.value, patch.cell.rawValue]), [
    ['A1', 'beta beta', 'beta beta'],
  ])

  const numberCell = sheet('active', { A1: { value: '12', rawValue: 12 } })
  const numberQuery = query({ text: '2', replacement: '3' })
  const numberMatch = findSheetMatches([numberCell], 'active', numberQuery)
  assert.equal(createSheetReplacePatches([numberCell], numberMatch, numberQuery, false, 0)[0]?.cell.rawValue, '13')

  const formulaQuery = query({ findBy: 'formula', text: 'alpha', replacement: 'gamma' })
  const formulaMatches = findSheetMatches([source], 'active', formulaQuery)
  const patches = createSheetReplacePatches([source], formulaMatches, formulaQuery, true, -1)
  assert.deepEqual(patches.map(patch => [patch.key, patch.cell.formula, patch.cell.cachedValue]), [['B1', '=gamma+1', undefined]])
})

test('value search follows the Canvas locale and date system for formatted values and formula caches', () => {
  const source = sheet('active', {
    A1: { value: '1234.5', rawValue: 1234.5, rawNumberFormat: '0.00', displayValue: '1234.50' },
    B1: { value: '0', rawValue: 0, rawNumberFormat: 'yyyy-mm-dd' },
    C1: { value: '', formula: '=0', rawValue: 0, rawNumberFormat: 'yyyy-mm-dd' },
    D1: { value: '', formula: '=1904-01-01', rawValue: null, displayValue: '=1904-01-01' },
  })
  const context = { date1904: true, region: 'de-DE' }
  const formatted = query({ wholeCell: true, text: '1234,50' })
  const result = findSheetMatches([source], 'active', formatted, [], false, context)
  assert.deepEqual(result.map(match => [match.key, match.replaceable]), [['A1', false]])
  assert.deepEqual(createSheetReplacePatches([source], result, formatted, true, -1), [])
  const dates = findSheetMatches([source], 'active', query({ wholeCell: true, text: '1904-01-01' }), [], false, context)
  assert.deepEqual(dates.map(match => [match.key, match.formula, match.replaceable]), [['B1', false, false], ['C1', true, false]])
  const raw = query({ wholeCell: true, text: '1234.5', replacement: '1500' })
  const rawHits = findSheetMatches([source], 'active', raw, [], false, context)
  assert.deepEqual(createSheetReplacePatches([source], rawHits, raw, false, 0).map(patch => patch.cell.rawValue), ['1500'])
  source.cells.A1.rawValue = 500
  assert.deepEqual(createSheetReplacePatches([source], rawHits, raw, false, 0), [])
})

test('single replacement from an unmatched cell follows column-priority search order', () => {
  const sheets = [sheet('active', { A2: { value: 'alpha' }, B2: { value: 'alpha' } })]
  const columnQuery = query({ direction: 'column' })
  const matches = findSheetMatches(sheets, 'active', columnQuery)
  assert.deepEqual(matches.map(match => match.key), ['A2', 'B2'])
  const targetIndex = nextSheetMatchIndex(matches, 'active', 'B1', 1, columnQuery.direction, sheets.map(sheet => sheet.id))
  assert.deepEqual(createSheetReplacePatches(sheets, matches, columnQuery, false, targetIndex).map(patch => [patch.key, patch.cell.value]), [
    ['B2', 'beta'],
  ])
})

test('single replacement from an unmatched sheet follows the complete workbook sheet order', () => {
  const sheets = [
    sheet('before', { A1: { value: 'alpha' } }),
    sheet('empty', {}),
    sheet('after', { A1: { value: 'alpha' } }),
  ]
  const workbookQuery = query({ scope: 'workbook' })
  const matches = findSheetMatches(sheets, 'empty', workbookQuery)
  assert.deepEqual(matches.map(match => match.sheetId), ['before', 'after'])
  const targetIndex = nextSheetMatchIndex(matches, 'empty', 'A1', 1, workbookQuery.direction, sheets.map(sheet => sheet.id))
  assert.deepEqual(createSheetReplacePatches(sheets, matches, workbookQuery, false, targetIndex).map(patch => [patch.sheetId, patch.key, patch.cell.value]), [
    ['after', 'A1', 'beta'],
  ])
})

test('single replacement targets only the selected replaceable match and whole-cell replacement replaces all content', () => {
  const source = sheet('active', { A1: { value: 'alpha alpha' }, B1: { value: 'alpha' } })
  const matches = findSheetMatches([source], 'active', query())
  assert.deepEqual(createSheetReplacePatches([source], matches, query(), false, 1).map(patch => patch.key), ['B1'])
  const fullCell = query({ wholeCell: true, text: 'alpha alpha', replacement: 'replaced' })
  const exactMatches = findSheetMatches([source], 'active', fullCell)
  assert.equal(createSheetReplacePatches([source], exactMatches, fullCell, false, 0)[0]?.cell.value, 'replaced')
})

test('view adapter preserves the explicit text type of a numeric replacement', () => {
  const workbook = createBlankWorkbook()
  const view = toExcelWorkbookView(workbook)
  const sheet = view.sheets[0]
  assert.ok(sheet)
  sheet.cells.A1 = { value: '13', rawValue: '13' }
  const updated = applyExcelWorkbookView(workbook, view)
  assert.equal(updated.sheets[0]?.cells['0:0']?.value, '13')
  assert.equal(typeof updated.sheets[0]?.cells['0:0']?.value, 'string')
})

test('batched find matches synchronous results and omits protected or subordinate merged cell content from the worker', async () => {
  const cells = Object.fromEntries(Array.from({ length: 4200 }, (_, index) => [
    `B${4200 - index}`, { value: index % 2 ? 'ALPHA' : 'Alpha partial' },
  ]))
  cells.A1 = { value: 'merged-anchor-secret' }; cells.A2 = { value: 'merged-subordinate-secret' }
  cells.C1 = { value: 'alpha' }; cells.D1 = { value: 'another-subordinate-secret' }
  const source = sheet('active', cells, {
    rowCount: 4200, merges: ['A1:A2', 'C1:D1'],
    rangeProtectionRules: [{ ownerUserId: 'owner', allowedUserIds: [], viewState: 'noOneElseCanView',
      ranges: [{ startRow: 1, endRow: 1, startCol: 0, endCol: 0 }] }],
  })
  const request = { sheets: [source], activeSheetId: source.id, query: query({ direction: 'column', wholeCell: true }),
    presentation: { userId: 'reader' } }
  const progress = [], submitted = []
  const compute = { submit(task, options) {
    assert.equal(options.ownership, 'transfer')
    assert.equal(task.params.wholeCell, true)
    const needle = Buffer.from(task.queryBytes).toString('utf16le'), indices = []
    for (let index = 0; index < task.params.rowCount; index++) {
      const value = Buffer.from(task.textBytes.subarray(task.offsets[index], task.offsets[index + 1])).toString('utf16le')
      assert.doesNotMatch(value, /secret/)
      if (value === needle) indices.push(index)
    }
    submitted.push(task.params.rowCount)
    return { promise: Promise.resolve({ documentId: options.documentId, modelRevision: options.modelRevision,
      output: { kind: 'validationListQuery', total: indices.length, indices: Uint32Array.from(indices) } }) }
  } }
  const result = await querySheetFindMatches(request, { compute: () => compute, unitId: 'unit', baseRevision: 9,
    signal: new AbortController().signal, onProgress: step => progress.push(step) })
  assert.ok(submitted.length >= 3)
  assert.equal(progress.at(-1).phase, 'ordering')
  assert.equal(progress.at(-1).examined, Object.keys(cells).length)
  assert.deepEqual(result, findSheetMatches([source], source.id, request.query, [], false, request.presentation))
  const indexOf = sheetFindIndexReader(result, source.id, 'column', [source.id])
  assert.equal(indexOf('C1'), result.length - 1)
  assert.equal(indexOf('D1'), -1)
  assert.equal(nextSheetMatchIndex(result, source.id, 'C1', 1, 'column'), 0)
})

test('cancelled and stale worksheet queries reject without producing retained matches', async () => {
  const source = sheet('active', { A1: { value: 'ALPHA '.repeat(12_000) } })
  const request = { sheets: [source], activeSheetId: source.id, query: query() }
  for (const stale of [false, true]) {
    const controller = new AbortController()
    let submitted = false, resolve
    const input = querySheetFindMatches(request, { unitId: 'unit', baseRevision: 5, signal: controller.signal,
      assertCurrent: () => { if (stale && submitted) throw new Error('stale marker') },
      compute: () => ({ submit(task) {
        submitted = true
        const promise = new Promise(done => { resolve = done })
        queueMicrotask(() => {
          if (!stale) controller.abort()
          resolve({ documentId: 'unit', modelRevision: 5, output: { kind: 'validationListQuery', total: 1, indices: Uint32Array.of(0) } })
        })
        return { promise }
      } }),
    })
    await assert.rejects(input, stale ? /stale marker/ : { code: 'COMPUTE_CANCELLED' })
    assert.ok(submitted)
  }
})

test('replace all preserves styled and linked text runs and maps expanding case folds to original character bounds', () => {
  const source = sheet('active', { A1: { value: 'Alpha plain ALPHA', richText: [
    { id: 'bold', text: 'Alpha', font: { bold: true }, hyperlink: 'https://example.test', hyperlinkId: 'link' },
    { id: 'plain', text: ' plain ', font: { italic: true } }, { id: 'last', text: 'ALPHA', font: { size: 18 } },
  ] }, A2: { value: 'İi İx' } })
  const original = structuredClone(source)
  const q = query(), matches = findSheetMatches([source], source.id, q)
  const patched = createSheetReplacePatches([source], matches, q, true, -1)[0].cell
  assert.equal(patched.value, 'beta plain beta')
  assert.deepEqual(patched.richText.map(run => [run.text, run.id, run.font]), [
    ['beta', 'bold', { bold: true }], [' plain ', 'plain', { italic: true }], ['beta', 'last', { size: 18 }],
  ])
  assert.equal(patched.richText[0].hyperlinkId, 'link')
  const folded = query({ text: 'i', replacement: 'Q' })
  const p = createSheetReplacePatches([source], findSheetMatches([source], source.id, folded), folded, true, -1)
  assert.equal(p.find(patch => patch.key === 'A2').cell.value, 'QQ Qx')
  assert.deepEqual(source, original)
})

test('replace all preparation yields and rejects cancellation and stale plans without modifying any source', async () => {
  const source = sheet('active', Object.fromEntries(Array.from({ length: 5000 }, (_, index) => [`A${index + 1}`, { value: 'alpha' }])))
  const request = { sheets: [source], activeSheetId: source.id, query: query() }
  const matches = findSheetMatches([source], source.id, request.query)
  const progress = []
  const patches = await prepareSheetFindReplacements(request, matches, true, -1,
    { signal: new AbortController().signal, onProgress: count => progress.push(count) })
  assert.equal(patches.length, 5000)
  assert.ok(progress.length > 1)
  assert.equal(source.cells.A1.value, 'alpha')
  for (const stale of [false, true]) {
    const controller = new AbortController()
    let yielded = false
    await assert.rejects(prepareSheetFindReplacements(request, matches, true, -1, {
      signal: controller.signal, assertCurrent: () => { if (stale && yielded) throw new Error('stale replace plan') },
      onProgress: () => { yielded = true; if (!stale) controller.abort() },
    }), stale ? /stale replace plan/ : { code: 'COMPUTE_CANCELLED' })
    assert.equal(source.cells.A5000.value, 'alpha')
  }
})
