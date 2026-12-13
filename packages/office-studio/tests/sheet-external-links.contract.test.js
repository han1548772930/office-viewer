import assert from 'node:assert/strict'
import { File } from 'node:buffer'
import { test, vi } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { EXTERNAL_LINK_PATH_TYPE, normalizeWorkbookExternalLinks } from '../src/domain/sheet-external-links.ts'
import { applyExternalWorkbookLinkChange, matchExternalWorkbookLinkSources, externalWorkbookLinkSummaries, workbookExternalLinkStartup } from '../src/features/sheet-workbench/sheet-external-link-service.ts'
import { captureSheetClipboard } from '../src/features/sheet-workbench/sheet-clipboard-data.ts'
import { sheetClipboardContent } from '../src/features/sheet-workbench/sheet-clipboard-content.ts'
import { createSheetClipboardPastePlan, applySheetClipboardPastePlan } from '../src/features/sheet-workbench/sheet-clipboard.ts'
import { parsePortableSheetClipboard, serializePortableSheetClipboard } from '../src/features/sheet-workbench/sheet-clipboard-portable.ts'
import { setSheetCellStyleProperties } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { bindExternalWorkbookLinkRuntime, registerWorkbookExternalLinkCommands, workbookExternalLinkTaskRunning, WORKBOOK_EXTERNAL_LINK_COMMANDS } from '../src/api/sheet-external-link-commands.ts'
import { readFormulaCandidateDetails } from '../src/compute/formula-candidate-details.ts'
import { recalculateWorkbookFormulas } from '../src/features/formula/formula-engine.ts'
import { sheetFormulaHostPolicy } from '../src/features/sheet-workbench/sheet-formula-policy.ts'
import { requireSheetClipboardLinkSource } from '../src/api/sheet-clipboard-commands.ts'

function link(filename, value) {
  const relationshipId = 'rIdLinkedWorkbook'
  return { relationshipId, relationships: [{ id: relationshipId, kind: EXTERNAL_LINK_PATH_TYPE, target: `../files/${filename}` }],
    sheetNames: ['Source'], definedNames: [], sheets: [{ sheetId: 0, cells: [{ row: 0, col: 0, kind: 'n', value: String(value) }] }] }
}

function fixture() {
  return { ...createBlankWorkbook(), id: 'linked-test', externalLinks: { updateMode: 'userSet', links: [link('first.xlsx', 11), link('second.xlsx', 22)] } }
}

test('Paste Link rejects a reopened source lifetime and portable data even when workbook and clipboard IDs match', () => {
  let source = fixture(), generation = 7, reads = 0
  const snapshot = captureSheetClipboard(source, { unitId: source.id, sheetId: source.activeSheetId,
    range: { startRow: 0, endRow: 0, startCol: 0, endCol: 0 } }, { id: 'live-copy', historyGeneration: generation })
  const api = { sheetClipboard: { clipboard: snapshot }, getWorkbookModel: () => source, getWorkbookIds: () => [source.id],
    editor: { history: { captureSavepoint: () => ({ generation }) } }, assertCanCopyContent() { reads++ }, assertCanViewRange() {} }
  assert.equal(requireSheetClipboardLinkSource(api, 'destination', snapshot), source)
  source = cloneModel(source); source.sheets[0].cells['0:0'] = createCell(0, 0, 'updated value')
  assert.equal(requireSheetClipboardLinkSource(api, 'destination', snapshot), source, 'content changes within the original lifetime remain linkable')
  generation++
  assert.throws(() => requireSheetClipboardLinkSource(api, 'destination', snapshot), /重新复制/)
  assert.equal(reads, 2)
  generation--
  assert.throws(() => requireSheetClipboardLinkSource(api, 'destination', { ...snapshot, portable: true }), /本工作台/)
})

test('disconnect freezes cached direct and indirect results, then renumbers link slots without editing ordinary strings', () => {
  const workbook = fixture(), sheet = workbook.sheets[0]
  workbook.metadata = { definedNames: [{ name: 'FirstValue', refersTo: "='[1]Source'!$A$1" }, { name: 'Alias', refersTo: '=FirstValue' }] }
  const put = (column, formula, value) => { sheet.cells[`0:${column}`] = { ...createCell(0, column, value), formula, dataType: 'formula', cachedDataType: 'number' } }
  put(0, '=Alias+1', 12)
  sheet.cells['0:0'].metadata = { source: { formula: '=Alias+1' } }
  put(1, `=INDIRECT("'[1]Source'!A1")`, 11)
  put(2, `='[2]Source'!A1+N("[2]Source!")`, 22)
  applyExternalWorkbookLinkChange(workbook, { kind: 'break', slots: [1] }, 'local-user')
  assert.deepEqual([sheet.cells['0:0'].formula, sheet.cells['0:0'].value, sheet.cells['0:0'].metadata], [null, 12, undefined])
  assert.equal(sheet.cells['0:1'].formula, null)
  assert.equal(sheet.cells['0:2'].formula, `='[1]Source'!A1+N("[2]Source!")`)
  assert.equal(workbook.externalLinks.links[0].relationships[0].target, '../files/second.xlsx')
  assert.equal(workbook.metadata.definedNames[0].refersTo, '=#REF!')
})

test('batch refresh validates actual source names, fails atomically, and publishes one candidate on success', async () => {
  vi.stubGlobal('File', File)
  let workbook = fixture(), revision = 0, permissionGeneration = 0, releases = 0, fail = true
  const initial = cloneModel(workbook), handlers = new Map(), history = []
  const studio = {
    currentUserId: 'local-user', isDisposed: false, isReadOnly: false,
    registerCommand(id, callback) { handlers.set(id, callback); return { dispose() { handlers.delete(id) } } },
    getWorkbookModel(id) { return id === workbook.id ? workbook : undefined }, getWorkbookRevision() { return revision },
    editor: { history: { captureSavepoint() { return { generation: 1 } } } },
    getWorkbookProtectionPermissionGeneration() { return permissionGeneration }, assertContentReadAllowed() {},
    async commitWorkbookAsync(_unit, _label, apply, options) {
      options.assertCurrent()
      assert.equal(options.recalculate, true)
      const draft = cloneModel(workbook); apply(draft); options.assertCurrent()
      history.push(workbook); workbook = draft; revision++; return true
    },
  }
  const registration = registerWorkbookExternalLinkCommands(studio, () => ({
    dispose() { releases++ }, async parse(file, options) {
      if (file.name === 'second.xlsx' && fail === true) throw new Error('second source unreadable')
      if (file.name === 'second.xlsx' && fail === 'permission') permissionGeneration++
      options.isCurrent()
      const model = createBlankWorkbook(); model.sheets[0].name = 'Source'
      model.sheets[0].cells['0:0'] = createCell(0, 0, file.name === 'first.xlsx' ? 101 : 202)
      return { kind: 'workbook', format: 'xlsx', capabilities: [], model }
    },
  }))
  try {
    const files = ['second.xlsx', 'first.xlsx'].map(name => new File(['fixture'], name))
    const links = externalWorkbookLinkSummaries(workbook)
    assert.throws(() => matchExternalWorkbookLinkSources(links, ['first.xlsx', 'unknown.xlsx']))
    const sources = matchExternalWorkbookLinkSources(links, files.map(file => file.name))
    const run = () => handlers.get(WORKBOOK_EXTERNAL_LINK_COMMANDS.change)(bindExternalWorkbookLinkRuntime(
      { unitId: workbook.id, kind: 'refreshAll', expectedRevision: revision, sources }, { files }))
    await assert.rejects(run, /second source unreadable/)
    assert.deepEqual(workbook, initial); assert.equal(history.length, 0); assert.equal(releases, 2)
    fail = 'permission'; await assert.rejects(run, /权限/)
    assert.deepEqual(workbook, initial); assert.equal(history.length, 0); assert.equal(releases, 4)
    fail = false; assert.equal(await run(), true)
    assert.equal(history.length, 1); assert.equal(releases, 6)
    assert.deepEqual(workbook.externalLinks.links.map(item => item.sheets[0].cells[0].value), ['101', '202'])
    assert.deepEqual(workbook.externalLinks.links.map(item => item.relationships[0].target), ['../files/first.xlsx', '../files/second.xlsx'])
    assert.deepEqual(history[0], initial)
  } finally { registration.dispose(); vi.unstubAllGlobals() }
})

test('protected formula is copied as cache only, including raw import and native array formula metadata', () => {
  const workbook = fixture(), sheet = workbook.sheets[0], secret = '=SUM(101010,42)'
  sheet.nativeProtection = { version: 1, flags: { sheet: true } }
  const cell = { ...createCell(0, 0, 101052), formula: secret, dataType: 'formula', cachedDataType: 'number',
    metadata: { source: { formula: secret }, nativeFormula: { formula: secret, ref: 'A1' }, chartDependencyFormulaSource: { formula: secret } } }
  setSheetCellStyleProperties(cell, { protection: { locked: false, hidden: true } })
  sheet.cells['0:0'] = cell
  const location = { unitId: workbook.id, sheetId: sheet.id, range: { startRow: 0, startCol: 0, endRow: 0, endCol: 0 } }
  const copied = captureSheetClipboard(workbook, location, { id: 'copy' })
  assert.equal(copied.cells['0:0'].value, 101052)
  assert.equal(copied.cells['0:0'].formula, null)
  assert.equal(copied.cells['0:0'].dataType, 'number')
  assert.ok(!JSON.stringify(copied).includes(secret))
  const { plain, html } = sheetClipboardContent(copied)
  assert.equal(plain, '101052')
  assert.ok(!html.includes(secret))
  assert.doesNotMatch(html, /data-office-formula=/)
  assert.equal(sheet.cells['0:0'].metadata.source.formula, secret)
  assert.deepEqual(Object.keys(captureSheetClipboard(workbook, location, { id: 'formulas', formulaOnly: true }).cells), [])
  assert.throws(() => captureSheetClipboard(workbook, location, { id: 'cut', copyType: 'cut' }), /隐藏公式/)
})

const location = (model, row = 0, col = 0, endCol = col) => ({ unitId: model.id, sheetId: model.sheets[0].id,
  range: { startRow: row, endRow: row, startCol: col, endCol } })

test('copy hides pending formula displays and keeps actual results under inherited protection', () => {
  const workbook = fixture(), sheet = workbook.sheets[0]
  sheet.nativeProtection = { version: 1, flags: { sheet: true } }
  sheet.rowStyles = { 0: { protection: { locked: false, hidden: true } } }
  sheet.cells['0:0'] = { ...createCell(0, 0, null), formula: '=UNICODE("X")', display: '=UNICODE("X")',
    dataType: 'formula', cachedDataType: null, metadata: { publicSharedFormulaId: 'shared-source' } }
  sheet.cells['0:1'] = { ...createCell(0, 1, 1234), formula: '=SUM(1200,34)', display: 'SUM(1200,34)',
    dataType: 'formula', cachedDataType: 'number' }
  sheet.cells['0:2'] = { ...createCell(0, 2, 5678), formula: '=SUM(5600,78)', display: '5,678',
    dataType: 'formula', cachedDataType: 'number' }
  const region = location(workbook, 0, 0, 2), copied = captureSheetClipboard(workbook, region, { id: 'pending-copy' })
  assert.deepEqual(Object.values(copied.cells).map(cell => [cell.formula, cell.value, cell.display]),
    [[null, null, ''], [null, 1234, '1234'], [null, 5678, '5,678']])
  const { plain, html } = sheetClipboardContent(copied)
  assert.equal(plain, '\t1234\t5,678')
  assert.doesNotMatch(html, /UNICODE|SUM\(|shared-source|data-office-formula=/)
  assert.equal(sheet.cells['0:0'].display, '=UNICODE("X")')
  delete sheet.nativeProtection
  assert.equal(captureSheetClipboard(workbook, region, { id: 'unprotected-copy' }).cells['0:0'].formula, '=UNICODE("X")')
})

test('cross-workbook formula pastes reindex owned slots, never adopt a foreign slot by number or transport its catalog in HTML', () => {
  const source = fixture(), destination = { ...fixture(), id: 'new-book', externalLinks: { links: [link('unrelated.xlsx', 99)] } }
  source.sheets[0].cells['0:0'] = { ...createCell(0, 0, 11), formula: `='[1]Source'!$A$1+N("[1]Source!")`, dataType: 'formula', cachedDataType: 'number' }
  const snapshot = captureSheetClipboard(source, location(source), { id: 'external-formula' })
  assert.deepEqual(snapshot.externalFormulaLinks.map(entry => entry.slot), [1])
  assert.doesNotMatch(serializePortableSheetClipboard(snapshot), /first\.xlsx|externalFormulaLinks/)
  const destinationBefore = cloneModel(destination)
  const plan = createSheetClipboardPastePlan(destination, location(destination), snapshot, 'formulas', { userId: 'local-user' })
  assert.deepEqual(destination, destinationBefore)
  applySheetClipboardPastePlan(destination, plan)
  assert.equal(destination.sheets[0].cells['0:0'].formula, `='[2]Source'!$A$1+N("[1]Source!")`)
  assert.equal(destination.externalLinks.links[0].sheets[0].cells[0].value, '99')
  assert.equal(destination.externalLinks.links[1].sheets[0].cells[0].value, '11')
  const later = createSheetClipboardPastePlan(destination, location(destination, 2, 2), snapshot, 'formulas', { userId: 'local-user' })
  assert.equal(later.workbookResources, undefined, 'a second paste should reuse the same source receipt')
  const portable = parsePortableSheetClipboard(JSON.stringify(snapshot), snapshot.id)
  assert.equal(portable.externalFormulaLinks, undefined, 'forged external path data in HTML is ignored')
  const unrelated = createSheetClipboardPastePlan(destinationBefore, location(destinationBefore), portable, 'formulas', { userId: 'local-user' })
  assert.equal(unrelated.sheetChanges[0].cells['0:0'].formula, '=#REF!+N("[1]Source!")')
  assert.equal(unrelated.workbookResources, undefined)
})

test('same-workbook copy rebinds after cache refresh and slot compaction without restoring a broken link', () => {
  const workbook = fixture(), sheet = workbook.sheets[0]
  for (const [col, slot] of [[0, 1], [1, 2]]) sheet.cells[`0:${col}`] = { ...createCell(0, col, slot * 11),
    formula: `='[${slot}]Source'!$A$1`, dataType: 'formula', cachedDataType: 'number' }
  const snapshot = captureSheetClipboard(workbook, location(workbook, 0, 0, 1), { id: 'before-break' })
  applyExternalWorkbookLinkChange(workbook, { kind: 'break', slots: [1] }, 'local-user')
  workbook.externalLinks.links[0].sheets[0].cells[0].value = '222'
  const plan = createSheetClipboardPastePlan(workbook, location(workbook, 2), snapshot, 'formulas', { userId: 'local-user' })
  applySheetClipboardPastePlan(workbook, plan)
  assert.equal(workbook.sheets[0].cells['2:0'].formula, '=#REF!')
  assert.equal(workbook.sheets[0].cells['2:1'].formula, "='[1]Source'!$A$1")
  assert.deepEqual(workbook.externalLinks.links, [link('second.xlsx', 222)])
})

test('portable formula cannot bind a matching book ID or bring an untrusted catalog', () => {
  const workbook = fixture(), live = workbook.sheets[0]
  live.cells['0:0'] = { ...createCell(0, 0, 11), formula: "='[1]Source'!A1", dataType: 'formula' }
  const snapshot = captureSheetClipboard(workbook, location(workbook), { id: 'source-id' })
  const foreign = parsePortableSheetClipboard(JSON.stringify({ ...snapshot, portable: false }), snapshot.id)
  const plan = createSheetClipboardPastePlan(workbook, location(workbook, 1), foreign, 'formulas', { userId: 'local-user' })
  applySheetClipboardPastePlan(workbook, plan)
  assert.equal(workbook.sheets[0].cells['1:0'].formula, '=#REF!')
  assert.equal(workbook.externalLinks.links.length, 2)
  assert.throws(() => createSheetClipboardPastePlan(workbook, location(workbook, 2), foreign, 'link', { userId: 'local-user' }), /工作表链接/)
})

test('Paste Link keeps selected cache cells and their reverse dependencies through the Worker DTO', async () => {
  const source = { ...createBlankWorkbook(), id: 'source', name: 'Budget 2027.xlsx' }, destination = { ...createBlankWorkbook(), id: 'destination' }
  const sheet = source.sheets[0]; sheet.name = "O'Brien"
  sheet.cells['0:0'] = createCell(0, 0, 27); sheet.cells['0:2'] = createCell(0, 2, 'outside the range')
  const snapshot = captureSheetClipboard(source, location(source, 0, 0, 1), { id: 'copy-link' })
  const target = location(destination, 2, 4), localTarget = location(source, 3, 0)
  const localPlan = createSheetClipboardPastePlan(source, localTarget, snapshot, 'link', { userId: 'local-user' })
  assert.equal(localPlan.sheetChanges[0].cells['3:0'].formula, "='O''Brien'!$A$1")
  assert.equal(localPlan.workbookResources, undefined)
  assert.throws(() => createSheetClipboardPastePlan(source, location(source), snapshot, 'link', { userId: 'local-user' }), /覆盖/)
  assert.throws(() => createSheetClipboardPastePlan(destination, target, snapshot, 'link', { userId: 'local-user' }), /同一工作台/)
  const plan = createSheetClipboardPastePlan(destination, target, snapshot, 'link', { userId: 'local-user', linkSourceName: source.name })
  assert.equal(destination.externalLinks, undefined)
  applySheetClipboardPastePlan(destination, plan)
  assert.equal(destination.sheets[0].cells['2:4'].formula, "='[1]O''Brien'!$A$1")
  assert.equal(destination.sheets[0].cells['2:5'].formula, "='[1]O''Brien'!$B$1")
  assert.equal(destination.externalLinks.links[0].relationships[0].target, 'Budget%202027.xlsx')
  assert.deepEqual(destination.externalLinks.links[0].sheets[0].cells, [{ row: 0, col: 0, kind: 'n', value: '27' }])

  const result = recalculateWorkbookFormulas(destination, undefined, sheetFormulaHostPolicy('local-user'))
  assert.equal(result.workbook.sheets[0].cells['2:4'].value, 27)
  assert.equal(result.workbook.sheets.length, 1)
  const details = JSON.parse(JSON.stringify({ dependencies: [...result.graph.dependencies],
    dependents: [...result.graph.dependents].map(([key, owners]) => [key, [...owners]]),
    diagnostics: result.diagnostics, graphDiagnostics: result.graph.diagnostics }))
  const { graph } = await readFormulaCandidateDetails(details, destination)
  const linkedId = '\u0000linked-workbook:1:0'
  const sheetId = destination.sheets[0].id
  assert.deepEqual([...graph.dependents.get(`${linkedId}!0:0`)], [`${sheetId}!2:4`])
  // A direct reference to an empty coordinate is still a valid graph target.
  assert.deepEqual([...graph.dependents.get(`${linkedId}!0:1`)], [`${sheetId}!2:5`])

  const protocolMismatch = { code: 'COMPUTE_PROTOCOL_MISMATCH' }
  for (const invalid of ['\u0000linked-workbook:2:0!0:0', '\u0000linked-workbook:1:1!0:0', `${linkedId}!0:16384`]) {
    await assert.rejects(readFormulaCandidateDetails({ ...details, dependents: [[invalid, [`${sheetId}!2:4`]]] }, destination), protocolMismatch)
  }
  await assert.rejects(readFormulaCandidateDetails({ ...details, dependencies: [[`${linkedId}!0:0`, []]] }, destination), protocolMismatch)
  await assert.rejects(readFormulaCandidateDetails(details, { ...destination, externalLinks: undefined }), protocolMismatch)
})

test('startup respects persisted update mode but cannot grant a source resolver', () => {
  const links = externalWorkbookLinkSummaries(fixture())
  assert.equal(workbookExternalLinkStartup('never', links, true), 'skip')
  assert.equal(workbookExternalLinkStartup('always', links, false), 'prompt')
  assert.equal(workbookExternalLinkStartup('userSet', links, true), 'prompt')
  assert.equal(workbookExternalLinkStartup('always', links, true), 'resolve')
  assert.equal(workbookExternalLinkStartup('always', [{ kind: 'opaque', target: 'native-target' }], true), 'skip')
})

test('cancelling an external source detaches a non-cooperative resolver and never parses its late file', async () => {
  vi.stubGlobal('File', File)
  const workbook = fixture(), handlers = new Map(), controller = new AbortController()
  let resolveFile, parses = 0
  const api = {
    currentUserId: 'local-user', isDisposed: false, isReadOnly: false,
    registerCommand(id, callback) { handlers.set(id, callback); return { dispose() { handlers.delete(id) } } },
    getWorkbookModel: () => workbook, getWorkbookRevision: () => 0,
    editor: { history: { captureSavepoint: () => ({ generation: 1 }) } },
    getWorkbookProtectionPermissionGeneration: () => 0, assertContentReadAllowed() {},
    workbookExternalLinkSourceResolver: () => new Promise(resolve => { resolveFile = resolve }),
    commitWorkbookAsync: () => assert.fail('cancelled source must not publish'),
  }
  const registration = registerWorkbookExternalLinkCommands(api, () => ({ dispose() {}, parse() { parses++; assert.fail('late file must not be read') } }))
  try {
    const pending = handlers.get(WORKBOOK_EXTERNAL_LINK_COMMANDS.change)(bindExternalWorkbookLinkRuntime(
      { unitId: workbook.id, kind: 'refreshResolved' }, { signal: controller.signal }))
    const rejected = assert.rejects(pending, { name: 'AbortError' })
    await Promise.resolve()
    assert.equal(workbookExternalLinkTaskRunning(api, workbook.id), true)
    controller.abort(); await rejected
    assert.equal(workbookExternalLinkTaskRunning(api, workbook.id), false)
    resolveFile(new File(['late'], 'late.xlsx')); await Promise.resolve(); await Promise.resolve()
    assert.equal(parses, 0)
  } finally { registration.dispose(); vi.unstubAllGlobals() }
})

test('trusted source resolution is per slot, checks the owner after awaiting, and never publishes a partial refresh', async () => {
  vi.stubGlobal('File', File)
  let workbook = fixture(), allowSecond = false, permissionGeneration = 1, revoke = false, commits = 0
  const requests = [], handlers = new Map()
  const api = {
    currentUserId: 'local-user', isDisposed: false, isReadOnly: false,
    registerCommand(id, callback) { handlers.set(id, callback); return { dispose() { handlers.delete(id) } } },
    getWorkbookModel: () => workbook, getWorkbookRevision: () => commits,
    editor: { history: { captureSavepoint: () => ({ generation: 1 }) } },
    getWorkbookProtectionPermissionGeneration: () => permissionGeneration, assertContentReadAllowed() {},
    async workbookExternalLinkSourceResolver(request) {
      requests.push([request.slot, request.target, request.unitId, request.userId])
      await Promise.resolve()
      if (revoke) permissionGeneration++
      return request.slot === 1 || allowSecond ? new File([String(request.slot)], 'local.xlsx') : undefined
    },
    async commitWorkbookAsync(_id, _label, apply, options) {
      options.assertCurrent(); const draft = cloneModel(workbook); apply(draft); options.assertCurrent()
      workbook = draft; commits++; return true
    },
  }
  const registration = registerWorkbookExternalLinkCommands(api, () => ({ dispose() {}, async parse(file, options) {
    options.isCurrent()
    const model = createBlankWorkbook(); model.sheets[0].name = 'Source'
    model.sheets[0].cells['0:0'] = createCell(0, 0, Number(await file.text()) * 101)
    return { kind: 'workbook', format: 'xlsx', capabilities: [], model }
  } }))
  try {
    const before = cloneModel(workbook), run = () => handlers.get(WORKBOOK_EXTERNAL_LINK_COMMANDS.change)({ unitId: workbook.id, kind: 'refreshResolved' })
    await assert.rejects(run, /没有为链接 \[2\]/); assert.deepEqual(workbook, before); assert.equal(commits, 0)
    allowSecond = true; revoke = true
    await assert.rejects(run, /权限/); assert.equal(commits, 0)
    revoke = false; assert.equal(await run(), true); assert.equal(commits, 1)
    assert.deepEqual(requests.slice(-2), [[1, '../files/first.xlsx', workbook.id, 'local-user'], [2, '../files/second.xlsx', workbook.id, 'local-user']])
    assert.deepEqual(workbook.externalLinks.links.map(item => item.sheets[0].cells[0].value), ['101', '202'])
    assert.equal(await run(), false, 'an unchanged receipt must not create another history entry')
    assert.equal(commits, 1)
  } finally { registration.dispose(); vi.unstubAllGlobals() }
})

// sdkjs/cell/model/Workbook.js removeExternalReferences (9d2138866d92)
// removes a link and updates surviving references in one content transaction.
test('disconnect remaps shape and nested SmartArt bindings without stale cached values', () => {
  const workbook = fixture(), sheet = workbook.sheets[0]
  const binding = formula => ({ formula, lastValue: 'cached', lastError: 'old error' })
  const data = { formulaBinding: binding("='[2]Source'!A1"), smartArt: {
    presentationShapes: { child: { data: { formulaBinding: binding("='[2]Source'!A2") } } },
    topology: { points: { node: { data: { formulaBinding: binding("='[2]Source'!A3") } } } },
  } }
  sheet.shapes = [{ id: 'linked-shape', sheetId: sheet.id, shapeData: data,
    source: { kind: 'preset', preset: 'rect' }, geometry: { left: 0, top: 0, width: 100, height: 60, rotation: 0 } }]
  applyExternalWorkbookLinkChange(workbook, { kind: 'break', slots: [1] }, 'local-user')
  assert.deepEqual(data.formulaBinding, { formula: "='[1]Source'!A1" })
  assert.deepEqual(data.smartArt.presentationShapes.child.data.formulaBinding, { formula: "='[1]Source'!A2" })
  assert.deepEqual(data.smartArt.topology.points.node.data.formulaBinding, { formula: "='[1]Source'!A3" })
  assert.equal(workbook.externalLinks.links.length, 1)
})


test('external defined names normalize one source expression and preserve local scope', () => {
  const input = link('origin.xlsx', 7)
  const expression = '=Source!$A$1'
  const normalize = name => normalizeWorkbookExternalLinks({ links: [{ ...input, definedNames: [name] }] })
  const local = { name: 'Price', sheetId: 0, formulaOrRefString: expression }
  const canonical = { name: 'Price', sheetId: 0, refersTo: expression }
  const catalog = normalize(local)
  assert.deepEqual(catalog.links[0].definedNames, [canonical])
  assert.deepEqual(normalize({ ...local, ...canonical }), catalog)
  assert.deepEqual(normalizeWorkbookExternalLinks(catalog), catalog)
  for (const refersTo of [null, '', '=Other!$A$1']) assert.throws(() => normalize({ ...local, refersTo }), TypeError)
  assert.throws(() => normalize({ ...local, formulaOrRefString: 0 }), TypeError)
})
