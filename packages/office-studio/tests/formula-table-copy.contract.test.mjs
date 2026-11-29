import assert from 'node:assert/strict'
import { test } from 'vitest'
import { remapCopiedFormulaTableReferences } from '../src/features/formula/formula-table-copy.ts'

// Runtime execution is deferred until the unified verification phase.
const orders = new Map([['Orders', 'Orders_2']])

test('copy remaps bare, structured, whitespace-separated and case-insensitive table tokens', () => {
  assert.equal(remapCopiedFormulaTableReferences('=SUM(Orders)+oRdErS [Amount]+Orders\t[[#Totals],[Amount]]', orders),
    '=SUM(Orders_2)+Orders_2 [Amount]+Orders_2\t[[#Totals],[Amount]]')
})

test('copy keeps double-quoted text, escaped quotes, implicit fields and other-table captions exact', () => {
  const formula = '=Orders[Amount]+"Orders[Amount] ""Orders"""+[@Orders]+Other[Orders]+Other[[#Data],[Orders]]'
  assert.equal(remapCopiedFormulaTableReferences(formula, orders),
    '=Orders_2[Amount]+"Orders[Amount] ""Orders"""+[@Orders]+Other[Orders]+Other[[#Data],[Orders]]')
})

test('function calls and larger identifiers never become copied table bindings', () => {
  const formula = '=Orders(1)+Orders (2)+PreOrders+OrdersSuffix+_Orders+Orders.Name+Orders\\Name+Orders'
  assert.equal(remapCopiedFormulaTableReferences(formula, orders),
    '=Orders(1)+Orders (2)+PreOrders+OrdersSuffix+_Orders+Orders.Name+Orders\\Name+Orders_2')
})

test('external workbook table forms and three-dimensional qualifiers retain their source identity', () => {
  const formula = "='[Book.xlsx]Data'!Orders[Amount]+[Book.xlsx]Data!Orders[Amount]+[Book.xlsx]!Orders[Amount]+[Book.xlsx]Orders[Amount]+Data:Report!Orders[Amount]+Orders[Amount]"
  assert.equal(remapCopiedFormulaTableReferences(formula, orders),
    "='[Book.xlsx]Data'!Orders[Amount]+[Book.xlsx]Data!Orders[Amount]+[Book.xlsx]!Orders[Amount]+[Book.xlsx]Orders[Amount]+Data:Report!Orders[Amount]+Orders_2[Amount]")
})

test('quoted sheet names containing table-like text remain exact while the following actual table changes', () => {
  assert.equal(remapCopiedFormulaTableReferences("='Orders[Amount]'!A1+'Owner''s Orders[Amount]'!Orders[Amount]", orders),
    "='Orders[Amount]'!A1+'Owner''s Orders[Amount]'!Orders_2[Amount]")
})

test('scoped names can shadow a bare table while explicit structured references still remap', () => {
  const visited = []
  const formula = '=Orders+Data!Orders+Report!Orders+Orders[Amount]+Data!Orders [Amount]'
  const copied = remapCopiedFormulaTableReferences(formula, orders, { bareNameIsTable: (name, sheet) => {
    visited.push([name, sheet]); return sheet === 'Report'
  } })
  assert.equal(copied, '=Orders+Data!Orders+Report!Orders_2+Orders_2[Amount]+Data!Orders_2 [Amount]')
  assert.deepEqual(visited, [['Orders', undefined], ['Orders', 'Data'], ['Orders', 'Report']])
})

test('sheet rebinding applies to matched structured and bare table qualifiers and escapes apostrophes', () => {
  const sheets = new Map([['data', "Owner's copy"], ['Report', 'Report (2)']])
  assert.equal(remapCopiedFormulaTableReferences("=Data!Orders[Amount]+DATA!Orders+'Report'!Orders+Data!A1+Other!Orders[Amount]", orders,
    { sheetNames: sheets }), "='Owner''s copy'!Orders_2[Amount]+'Owner''s copy'!Orders_2+'Report (2)'!Orders_2+Data!A1+Other!Orders_2[Amount]")
})

test('a shadowed bare name retains its original qualifier when a copied sheet map is present', () => {
  assert.equal(remapCopiedFormulaTableReferences('=Data!Orders+Data!Orders[Amount]', orders,
    { bareNameIsTable: () => false, sheetNames: new Map([['Data', 'Copy']]) }), '=Data!Orders+\'Copy\'!Orders_2[Amount]')
})

test('table names with unchanged spelling can still rebind a copied sheet qualifier', () => {
  assert.equal(remapCopiedFormulaTableReferences('=Data!Orders[Amount]+Orders', new Map([['Orders', 'Orders']]),
    { sheetNames: new Map([['Data', 'Copy']]) }), "='Copy'!Orders[Amount]+Orders")
})

test('a destination that is another copied source never receives a second rename', () => {
  const names = new Map([['Orders', 'Budget'], ['Budget', 'Budget_2']])
  const formula = '=Orders[Amount]+Budget[Amount]+SUM(Orders)+SUM(Budget)'
  const expected = '=Budget[Amount]+Budget_2[Amount]+SUM(Budget)+SUM(Budget_2)'
  assert.equal(remapCopiedFormulaTableReferences(formula, names), expected)
  assert.equal(remapCopiedFormulaTableReferences(formula, new Map([...names].reverse())), expected)
})

test('swaps and longer rename cycles remain simultaneous for repeated original tokens', () => {
  const formula = '=Alpha[Value]+Beta[Value]+Gamma[Value]+Alpha+Beta+Gamma+Alpha[Value]'
  assert.equal(remapCopiedFormulaTableReferences(formula, new Map([['Alpha', 'Beta'], ['Beta', 'Gamma'], ['Gamma', 'Alpha']])),
    '=Beta[Value]+Gamma[Value]+Alpha[Value]+Beta+Gamma+Alpha+Beta[Value]')
  assert.equal(remapCopiedFormulaTableReferences('=Alpha+Beta', new Map([['Alpha', 'Beta'], ['Beta', 'Alpha']])), '=Beta+Alpha')
})

test('sheet destinations matching a table source cannot trigger a later rename', () => {
  assert.equal(remapCopiedFormulaTableReferences('=Data!Orders[Amount]+Budget[Amount]', new Map([['Orders', 'Revenue'], ['Budget', 'Budget_2']]),
    { sheetNames: new Map([['Data', 'Budget']]) }), "='Budget'!Revenue[Amount]+Budget_2[Amount]")
})

test('authored control codes cannot collide with the temporary copy slots', () => {
  const text = '\u0000\u0001\u0000\u0001\u0001\u0000\u0001\u0001\u0001'
  const formula = `=Orders[Amount]+"${text}"+Budget[Amount]`
  assert.equal(remapCopiedFormulaTableReferences(formula, new Map([['Orders', 'Budget'], ['Budget', 'Budget_2']])),
    `=Budget[Amount]+"${text}"+Budget_2[Amount]`)
})

test('Unicode table identifiers retain combining characters and escaped structured captions', () => {
  assert.equal(remapCopiedFormulaTableReferences("=Cafe\u0301[Amount]+Cafe\u0301 [#'@Total]+收入[金额]", new Map([['Cafe\u0301', 'Cafe\u0301_2'], ['收入', '收入_2']])),
    "=Cafe\u0301_2[Amount]+Cafe\u0301_2 [#'@Total]+收入_2[金额]")
})

test('copy keeps both mapping inputs intact and resolves the original bare table name', () => {
  const names = new Map(orders), sheets = new Map([['Data', 'Copy']]), before = [...names], sheetBefore = [...sheets]
  let calls = 0
  const formula = "=Orders+Orders[Amount]+\'[Book.xlsx]Data\'!Orders[Amount]+\"Orders\""
  assert.equal(remapCopiedFormulaTableReferences(formula, names, { sheetNames: sheets, bareNameIsTable: () => { calls++; return true } }),
    "=Orders_2+Orders_2[Amount]+\'[Book.xlsx]Data\'!Orders[Amount]+\"Orders\"")
  assert.equal(calls, 1)
  assert.deepEqual([...names], before); assert.deepEqual([...sheets], sheetBefore)
})

test('an empty table map preserves the whole formula and does not rebind unrelated sheet references', () => {
  const formula = '=Data!Orders[Amount]+Data!A1+"Orders"'
  assert.equal(remapCopiedFormulaTableReferences(formula, new Map(), { sheetNames: new Map([['Data', 'Copy']]) }), formula)
})
