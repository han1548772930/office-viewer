import assert from 'node:assert/strict'
import { File } from 'node:buffer'
import { test, vi } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { EXTERNAL_LINK_PATH_TYPE } from '../src/domain/sheet-external-links.ts'
import { applyExternalWorkbookLinkChange, matchExternalWorkbookLinkSources, externalWorkbookLinkSummaries } from '../src/features/sheet-workbench/sheet-external-link-service.ts'
import { captureSheetClipboard } from '../src/features/sheet-workbench/sheet-clipboard-data.ts'
import { bindExternalWorkbookLinkRuntime, registerWorkbookExternalLinkCommands, WORKBOOK_EXTERNAL_LINK_COMMANDS } from '../src/api/sheet-external-link-commands.ts'

function link(filename, value) {
  const relationshipId = 'rIdLinkedWorkbook'
  return { relationshipId, relationships: [{ id: relationshipId, kind: EXTERNAL_LINK_PATH_TYPE, target: `../files/${filename}` }],
    sheetNames: ['Source'], definedNames: [], sheets: [{ sheetId: 0, cells: [{ row: 0, col: 0, kind: 'n', value: String(value) }] }] }
}

function fixture() {
  return { ...createBlankWorkbook(), id: 'linked-test', externalLinks: { updateMode: 'userSet', links: [link('first.xlsx', 11), link('second.xlsx', 22)] } }
}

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
  cell.style.protection = { locked: false, hidden: true }
  sheet.cells['0:0'] = cell
  const location = { unitId: workbook.id, sheetId: sheet.id, range: { startRow: 0, startCol: 0, endRow: 0, endCol: 0 } }
  const copied = captureSheetClipboard(workbook, location, { id: 'copy' })
  assert.equal(copied.cells['0:0'].value, 101052)
  assert.equal(copied.cells['0:0'].formula, null)
  assert.equal(copied.cells['0:0'].dataType, 'number')
  assert.ok(!JSON.stringify(copied).includes(secret))
  assert.equal(sheet.cells['0:0'].metadata.source.formula, secret)
  assert.deepEqual(Object.keys(captureSheetClipboard(workbook, location, { id: 'formulas', formulaOnly: true }).cells), [])
  assert.throws(() => captureSheetClipboard(workbook, location, { id: 'cut', copyType: 'cut' }), /隐藏公式/)
})
