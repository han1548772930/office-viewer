import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { normalizeWorkbookExternalLinks } from '../src/domain/sheet-external-links.ts'
import { evaluateFormula } from '../src/features/formula/formula-engine.ts'
import { mapExternalFormulaSlots } from '../src/features/formula/formula-external-slots.ts'
import { externalLambdaCatalog } from '../src/features/formula/formula-external-sources.ts'
import { captureExternalWorkbookCache } from '../src/features/sheet-workbench/sheet-external-link-service.ts'

async function source(restricted = false) {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  sheet.name = 'Data'
  const range = { startRow: 1, endRow: 4, startCol: 2, endCol: 3 }
  book.tables = [{ name: 'Inventory', sheetId: sheet.id, range, showHeaderRow: true, showTotalsRow: true,
    columns: [{ name: 'Label' }, { name: 'Cost' }] }]
  if (restricted) sheet.rangeProtectionRules = [{ ownerUserId: 'author', viewState: 'noOneElseCanView',
    editState: 'onlyMe', allowedUserIds: [], ranges: [{ ...range, endRow: 1 }] }]
  for (const [row, value] of [[1, 'Cost'], [2, 100], [3, 20], [4, 120]]) sheet.cells[`${row}:3`] = createCell(row, 3, value)
  return captureExternalWorkbookCache(book, 'reader', () => {})
}

test('qualified and directory-level structured references resolve inside one authorized link', async () => {
  const link = await source(), target = createBlankWorkbook()
  link.definedNames.push({ name: 'LinkedTotal', refersTo: '=SUM(Inventory[Cost])' })
  target.externalLinks = normalizeWorkbookExternalLinks({ links: [link] })
  const evaluate = text => evaluateFormula(text, target, target.sheets[0].id)
  assert.equal(evaluate('=SUM([1]Inventory[Cost])'), 120)
  assert.equal(evaluate("=SUM('[1]Data'!Inventory[[#All],[Cost]])"), 240)
  assert.equal(evaluate('=[1]LinkedTotal'), 120)
  assert.equal(evaluate('=SUM(INDIRECT("[1]Inventory[Cost]"))'), 120)
  assert.equal(evaluate('=[1]Data!Inventory[[#Headers],[Cost]]'), 'Cost')
  assert.deepEqual(evaluate('=[1]Missing!Inventory[Cost]'), { kind: 'error', code: '#REF!' })
  assert.deepEqual(evaluate('=[1]Inventory[@Cost]'), { kind: 'error', code: '#REF!' })
  assert.equal(mapExternalFormulaSlots('=[1]Inventory[Cost]', () => 8), '=[8]Inventory[Cost]')
  assert.equal(mapExternalFormulaSlots('=[1]Inventory[Cost]', () => null), '=#REF!')
  assert.equal(mapExternalFormulaSlots("='[1]Data'!Inventory[Cost]", () => null), '=#REF!')
  const before = externalLambdaCatalog(target, '[1]')
  link.tables[0].columns[1] = 'Amount'
  target.externalLinks = normalizeWorkbookExternalLinks({ links: [link] })
  assert.notEqual(externalLambdaCatalog(target, '[1]'), before)
  assert.deepEqual(evaluate('=[1]Inventory[Cost]'), { kind: 'error', code: '#REF!' })
})

test('an unreadable header hides its table schema and duplicate aliases never bind', async () => {
  const denied = await source(true)
  assert.equal(denied.tables, undefined)
  assert.ok(denied.sheets[0].cells.every(cell => cell.row > 1))
  const link = await source()
  link.tables[0].columns[0] = 'cOST'
  assert.throws(() => normalizeWorkbookExternalLinks({ links: [link] }), /无效/)
})
