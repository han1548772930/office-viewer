import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { assertProtectionRangesAvailable, assertRangeProtectionChanges, canEditProtectedRanges,
  createSheetRangeProtectionRule, createWorksheetProtectionRule, normalizeProtectionRanges, parseProtectionRanges, protectionDraftRanges,
  setSheetRangeProtectionRule, validateSheetRangeProtectionRule } from '../src/features/sheet-protection/range-protection.ts'
import { protectionRangesConflict } from '../src/features/sheet-protection/sheet-protection-range-conflicts.ts'
import { isWholeSheetProtection, protectionEntryAccess, sheetProtectionList } from '../src/features/sheet-protection/sheet-protection-list.ts'
import { captureSheetProtectionUiHost } from '../src/components/spreadsheet/sheet-protection-ui-host.ts'

// Deferred contract drafts: these do not claim browser/IME/server or native Office acceptance.
const range = (row, col = 0, endRow = row, endCol = col) => ({ startRow: row, endRow, startCol: col, endCol })
const rule = (id, ranges, owner = 'owner') => createSheetRangeProtectionRule({ id, permissionId: `${id}-permission`, ranges,
  description: id, editState: 'onlyMe', viewState: 'othersCanView', allowedUserIds: [] }, ranges, owner)
const overlap = (left, right) => left.startRow <= right.endRow && left.endRow >= right.startRow
  && left.startCol <= right.endCol && left.endCol >= right.startCol

test('protection input preserves quoted multi-area references and whole axes on the current sheet', () => {
  assert.deepEqual(parseProtectionRanges("'A, B''s'!$B$2:D4; F6\n$H:$I", "A, B's"), [range(1, 1, 3, 3), range(5, 5), range(0, 7, 1_048_575, 8)])
  assert.deepEqual(parseProtectionRanges('$2:$4'), [range(1, 0, 3, 16_383)])
  for (const input of ['Other!A1', "'missing!A1", 'A0', 'B2:A1', 'XFE1', '1:1048577', 'A1,invalid']) {
    assert.throws(() => parseProtectionRanges(input, 'Current'))
  }
})

test('normalization de-duplicates exact areas without protecting cells in the gaps', () => {
  const areas = [range(0), range(4, 4), range(0)], normalized = normalizeProtectionRanges(areas)
  assert.deepEqual(normalized, [range(0), range(4, 4)]); assert.notEqual(normalized[0], areas[0])
  const sheet = { rangeProtectionRules: [rule('multi', normalized)] }
  assert.equal(canEditProtectedRanges(sheet, [range(2, 2)], 'guest'), true)
  assert.equal(canEditProtectedRanges(sheet, [range(4, 4)], 'guest'), false)
  assert.throws(() => normalizeProtectionRanges([range(0), range(-1)]))
})

test('range conflict checks distinguish shared inclusive edges from adjacent rows and columns', () => {
  assert.equal(protectionRangesConflict([range(0, 0, 2, 2)], [range(2, 2, 3, 3)]), true)
  assert.equal(protectionRangesConflict([range(0, 0, 2, 2)], [range(3, 0, 4, 2)]), false)
  assert.equal(protectionRangesConflict([range(0, 0, 2, 2)], [range(0, 3, 2, 4)]), false)
  assert.equal(protectionRangesConflict([range(0), range(0)], []), true)
  assert.equal(protectionRangesConflict([range(0, 0, 1_048_575, 16_383)], [range(1_048_575, 16_383)]), true)
  assert.equal(protectionRangesConflict([range(9)], [range(0), range(0)]), false)
})

test('range sweep agrees with an independent rectangle oracle and handles many disjoint scopes', () => {
  let seed = 731
  const random = () => { seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0; return seed % 31 }
  for (let sample = 0; sample < 100; sample++) {
    const make = () => { const row = random(), col = random(); return range(row, col, row + random() % 4, col + random() % 4) }
    const proposed = Array.from({ length: 7 }, make), existing = Array.from({ length: 9 }, make)
    const expected = proposed.some((item, index) => proposed.slice(index + 1).some(other => overlap(item, other))
      || existing.some(other => overlap(item, other)))
    assert.equal(protectionRangesConflict(proposed, existing), expected)
  }
  assert.equal(protectionRangesConflict(Array.from({ length: 10_000 }, (_, row) => range(row * 2)), []), false)
})

test('rule updates move protected areas, retain identities and order, and reject conflicts atomically', () => {
  const sheet = { rangeProtectionRules: [rule('first', [range(0)]), rule('second', [range(4)])] }
  const updated = { ...sheet.rangeProtectionRules[0], ranges: [range(1), range(2, 2)], metadata: { retained: true } }
  setSheetRangeProtectionRule(sheet, updated)
  assert.deepEqual(sheet.rangeProtectionRules.map(rule => rule.id), ['first', 'second'])
  assert.equal(sheet.rangeProtectionRules[0].permissionId, 'first-permission')
  assert.equal(canEditProtectedRanges(sheet, [range(0)], 'guest'), true)
  assert.equal(canEditProtectedRanges(sheet, [range(1)], 'guest'), false)
  const before = structuredClone(sheet)
  assert.throws(() => setSheetRangeProtectionRule(sheet, { ...updated, ranges: [range(4)] }), /相交/)
  assert.throws(() => setSheetRangeProtectionRule(sheet, { ...updated, ranges: [range(1, 0, 2), range(2)] }), /相交/)
  assert.deepEqual(sheet, before)
})

test('worksheet protection rejects new range rules even for the worksheet owner', () => {
  const sheet = { rangeProtectionRules: [], worksheetProtection: createWorksheetProtectionRule({ editState: 'onlyMe',
    viewState: 'othersCanView', allowedUserIds: [] }, 'owner') }
  assert.throws(() => assertProtectionRangesAvailable(sheet, [range(0)]), /整表保护/)
  assert.throws(() => setSheetRangeProtectionRule(sheet, rule('new', [range(0)])), /整表保护/)
  assert.deepEqual(sheet.rangeProtectionRules, [])
})

test('rule validation rejects incomplete ownership, bad states, users and geometry before storing', () => {
  const original = rule('valid', [range(0)])
  for (const patch of [{ permissionId: '' }, { ownerUserId: ' ' }, { ranges: [] }, { ranges: [range(-1)] },
    { editState: 'other' }, { viewState: 'other' }, { allowedUserIds: [1] }, { description: 'x'.repeat(256) },
    { editState: 'designedUserCanEdit', allowedUserIds: [] }]) assert.throws(() => validateSheetRangeProtectionRule({ ...original, ...patch }))
  const normalized = validateSheetRangeProtectionRule({ ...original, allowedUserIds: [' editor ', 'editor'], description: '  Budget  ' })
  assert.deepEqual(normalized.allowedUserIds, ['editor']); assert.equal(normalized.description, 'Budget')
})

test('generic workbook changes cannot rewrite or delete another rule even for an allowed cell editor', () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  sheet.rangeProtectionRules = [{ ...rule('other', [range(0)], 'other-owner'), editState: 'designedUserCanEdit', allowedUserIds: ['owner'] }]
  for (const change of [draft => { draft.sheets[0].rangeProtectionRules[0].ranges = [range(1)] },
    draft => { draft.sheets[0].rangeProtectionRules = [] }, draft => { draft.sheets[0].rangeProtectionRules[0].ownerUserId = 'owner' }]) {
    const candidate = structuredClone(workbook); change(candidate)
    assert.throws(() => assertRangeProtectionChanges(workbook, candidate, 'owner'), /创建者/)
  }
  const duplicate = structuredClone(workbook); duplicate.sheets[0].rangeProtectionRules.push(duplicate.sheets[0].rangeProtectionRules[0])
  assert.throws(() => assertRangeProtectionChanges(workbook, duplicate, 'owner'), /重复/)
})

function standalone() {
  const model = createBlankWorkbook(); model.id = 'standalone-protection'; model.sheets[0].cells['0:0'] = createCell(0, 0, 'kept')
  let view = toExcelWorkbookView(model), user = 'owner', active = true
  const history = [], context = { studio: () => undefined, workbookId: () => view.id, sheetId: () => view.sheets[0].id, active: () => active }
  const adapter = { workbook: () => view, userId: () => user, region: () => 'zh-CN', commit(candidate, owner) {
    if (!owner.current()) return false
    history.push(structuredClone(view)); view = toExcelWorkbookView(candidate); return true
  } }
  return { context, adapter, history, capture: () => captureSheetProtectionUiHost(context, adapter), view: () => view,
    replace: next => { view = next }, user: next => { user = next }, active: value => { active = value } }
}

test('standalone protection edits publish the existing view once and preserve disjoint ranges and content', () => {
  const h = standalone(), host = h.capture(), added = rule('standalone', [range(0), range(4, 4)])
  assert.equal(host.execute('sheet.command.set-range-protection', { rule: added }), true)
  assert.equal(h.history.length, 1); assert.equal(h.view().sheets[0].cells.A1.value, 'kept')
  assert.deepEqual(host.getModel().sheets[0].rangeProtectionRules[0].ranges, [range(0), range(4, 4)])
  const next = h.capture(); assert.equal(next.execute('sheet.command.remove-range-protection', { ruleId: added.id }), true)
  assert.equal(h.history.length, 2); assert.deepEqual(h.view().sheets[0].rangeProtectionRules, [])
  h.replace(h.history[1]); assert.equal(h.view().sheets[0].rangeProtectionRules[0].id, added.id)
})

test('standalone same-ID replacement, in-place edits, user changes and teardown reject retained requests', () => {
  for (const change of [h => h.replace(structuredClone(h.view())), h => { h.view().sheets[0].cells.A1.value = 'later' },
    h => { h.view().activeSheetId = 'another-sheet' }, h => h.user('other'), h => h.active(false), (_h, host) => host.revoke()]) {
    const h = standalone(), host = h.capture(); change(h, host)
    assert.equal(host.current(), false)
    assert.throws(() => host.execute('sheet.command.set-range-protection', { rule: rule('stale', [range(0)]) }), /已变化/)
    assert.equal(h.history.length, 0)
  }
})

test('standalone whole-sheet protection and removal share the same owner and no-op publication rules', () => {
  const h = standalone(), host = h.capture(), added = createWorksheetProtectionRule({ editState: 'onlyMe', viewState: 'othersCanView', allowedUserIds: [] }, 'owner')
  assert.equal(host.execute('sheet.command.add-worksheet-protection', { rule: added }), true)
  assert.equal(h.history.length, 1)
  const next = h.capture(); assert.equal(next.execute('sheet.command.add-worksheet-protection', { rule: added }), false)
  assert.equal(h.history.length, 1); assert.equal(next.execute('sheet.command.delete-worksheet-protection', {}), true)
  assert.equal(h.history.length, 2); assert.equal(h.view().sheets[0].worksheetProtection, null)
  assert.equal(next.getModel().sheets[0].worksheetProtection, undefined)
})

test('protection sidebar filters by active sheet, visibility and readable scope, retaining stable rule identities', () => {
  const sheet = createBlankWorkbook().sheets[0]
  sheet.rangeProtectionRules = [rule('shared', [range(0), range(2, 3)]), { ...rule('private', [range(3)], 'other'), viewState: 'noOneElseCanView' }]
  const peer = { ...structuredClone(sheet), id: 'peer', name: 'Peer', rangeProtectionRules: [rule('shared', [range(1, 1)])] }
  const hidden = { ...peer, id: 'hidden', visible: false }
  const list = (all, read = () => true) => sheetProtectionList([sheet, peer, hidden], sheet.id, all, 'owner', read)
  assert.deepEqual(list(false).map(row => row.ruleId), ['shared'])
  assert.deepEqual(list(true).map(row => row.sheetId), [sheet.id, peer.id])
  const [item] = list(true, id => id === peer.id)
  assert.equal(item.label, 'Peer(B2)')
  item.ranges[0].startRow = 99
  assert.equal(peer.rangeProtectionRules[0].ranges[0].startRow, 1)
})
test('whole-sheet protection is a single exact rectangle, including the last visible model row and column', () => {
  const sheet = { ...createBlankWorkbook().sheets[0], rowCount: 20, columnCount: 5 }
  sheet.worksheetProtection = createWorksheetProtectionRule({ editState: 'onlyMe', viewState: 'othersCanView', allowedUserIds: [] }, 'owner')
  const [item] = sheetProtectionList([sheet], sheet.id, false, 'owner', () => true)
  assert.equal(item.kind, 'worksheet')
  assert.deepEqual(item.ranges, [range(0, 0, 19, 4)])
  assert.equal(isWholeSheetProtection(item.ranges, sheet), true)
  assert.equal(isWholeSheetProtection([range(0, 0, 18, 4)], sheet), false)
  assert.equal(isWholeSheetProtection([range(0, 0, 9, 4), range(10, 0, 19, 4)], sheet), false)
  assert.deepEqual(sheetProtectionList([sheet], sheet.id, true, 'owner', () => false), [])
})

test('permission list keeps the right to edit cells separate from ownership and checks peer identity', () => {
  const sheet = createBlankWorkbook().sheets[0]
  sheet.rangeProtectionRules = [{ ...rule('same', [range(0)]), editState: 'designedUserCanEdit', allowedUserIds: ['member'] }]
  const [entry] = sheetProtectionList([sheet], sheet.id, true, 'owner', () => true)
  const access = (user, manage = true, item = entry) => protectionEntryAccess(sheet, item, user, manage)
  assert.deepEqual(access('owner'), { editable: true, manageable: true })
  assert.deepEqual(access('member'), { editable: true, manageable: false })
  assert.deepEqual(access('reader'), { editable: false, manageable: false })
  assert.equal(access('owner', false).manageable, false)
  for (const change of [{ sheetId: 'peer' }, { ruleId: 'new' }, { owner: 'peer' }, { permissionId: 'replaced' }, { kind: 'worksheet' }]) {
    assert.equal(access('owner', true, { ...entry, ...change }), undefined)
  }
})

test('range field expands row and column references to the current dimensions and rejects duplicate draft areas', () => {
  const sheet = { ...createBlankWorkbook().sheets[0], name: "O'Brien, West", rowCount: 20, columnCount: 5 }
  const parse = value => protectionDraftRanges(value, sheet)
  assert.deepEqual(parse("'O''Brien, West'!$A:$B"), [range(0, 0, 19, 1)])
  assert.deepEqual(parse('2:$5'), [range(1, 0, 4, 4)])
  assert.equal(isWholeSheetProtection(parse('A:E'), sheet), true)
  assert.deepEqual(parseProtectionRanges('A:A, A:A'), [range(0, 0, 1048575, 0)])
  assert.throws(() => parse('A:A,A1:A20'), /重叠/)
  assert.throws(() => parse('A:A,5:6'), /相交/)
  assert.throws(() => parse('Other!A1'), /当前工作表/)
  sheet.rangeProtectionRules = [rule('editing', [range(0)])]
  assert.throws(() => parse('A:A'), /相交/)
  assert.deepEqual(protectionDraftRanges('A:A', sheet, 'editing'), [range(0, 0, 19, 0)])
})
