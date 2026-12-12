import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { evaluateFormula, evaluateFormulaArray, createFormulaDependencyGraph, recalculateWorkbookFormulas } from '../src/features/formula/formula-engine.ts'
import { parseFormula, readFormulaNodeSourceSpan } from '../src/features/formula/formula-parser.ts'

function fixture() {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  sheet.name = 'Data'
  for (const [row, column, value] of [[0, 0, 11], [1, 0, 12], [0, 2, 31], [1, 2, 32], [0, 3, 41]]) {
    sheet.cells[`${row}:${column}`] = createCell(row, column, value)
  }
  const other = { ...sheet, id: 'other', name: "O'Brien", cells: { '0:0': createCell(0, 0, 70) } }
  book.sheets.push(other)
  book.metadata = { ...book.metadata, definedNames: [
    { name: 'Blocks', refersTo: 'Data!$A$1:$A$2,Data!$C$1:$C$2' },
    { name: 'Rate', refersTo: '=100' },
    { name: 'AddTax', localSheetId: 0, refersTo: '=LAMBDA(x,x+1)' },
    { name: 'AddTax', localSheetId: 1, refersTo: '=_xlfn.LAMBDA(_xlpm.x,_xlpm.x+$A$1)' },
  ] }
  return { book, sheet, scalar: text => evaluateFormula(text, book, sheet.id), array: text => evaluateFormulaArray(text, book, sheet.id) }
}

const error = code => ({ kind: 'error', code })

test('parenthesized areas retain child addresses and do not absorb function or array separators', () => {
  const text = 'INDEX((A6:B6,C6:D7),1,1,2)', node = parseFormula('=' + text)
  assert.equal(node.arguments.length, 4)
  assert.equal(node.arguments[0].name, 'CUBE')
  assert.deepEqual(node.arguments[0].arguments.map(child => {
    const { start, end } = readFormulaNodeSourceSpan(child)
    return text.slice(start, end)
  }), ['A6:B6', 'C6:D7'])
  assert.throws(() => parseFormula('=A1,C1'))
  assert.throws(() => parseFormula('=INDEX((A1,),1,1,1)'))
  const { scalar } = fixture()
  assert.equal(scalar('=SUM(1,2,3)'), 6)
  assert.equal(scalar('=INDEX((A1:A2,(C1:C2,D1)),1,1,3)'), 41)
  assert.equal(scalar('=AREAS(Blocks)'), 2)
  assert.equal(scalar('=INDEX(Blocks,2,1,2)'), 32)
  assert.equal(scalar('=SUM(INDEX(Blocks,0,1,2))'), 63)
  assert.deepEqual(scalar('=INDEX(Blocks,1,1,0)'), error('#VALUE!'))
  assert.deepEqual(scalar('=INDEX(Blocks,1,1,3)'), error('#REF!'))
  assert.deepEqual(scalar("=INDEX((A1,'O''Brien'!A1),1,1,1)"), error('#VALUE!'))
})

test('INDEX broadcasts only its selectors, preserving complete areas and per-result errors', () => {
  const { array } = fixture()
  const result = array('=INDEX((A1:A2,C1:C2),{1;2},1,{2,1,3})')
  assert.deepEqual([result.rows, result.columns], [2, 3])
  assert.deepEqual(result.values, [31, 11, error('#REF!'), 32, 12, error('#REF!')])
})

test('native local parameters and explicitly scoped LAMBDAs preserve lexical and sheet ownership', () => {
  const { scalar, array } = fixture()
  assert.equal(scalar('=_xlfn.LET(_xlpm.Rate,7,_xlpm.rate+Rate)'), 107)
  assert.equal(scalar('=_xlfn.LET(_xlpm.fn,_xlfn.LAMBDA(_xlpm.arg,_xlpm.arg+1),_xlpm.fn(7))'), 8)
  assert.equal(scalar("='O''Brien'!AddTax(A1)"), 81)
  assert.deepEqual(scalar("='Missing'!SUM(1)"), error('#REF!'))
  assert.deepEqual(array('=_xlfn.MAP(A1:A2,_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2))').values, [22, 24])
})

function spillFixture(offset, sheetId) {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  sheet.cells = {
    '0:0': { ...createCell(0, 0, 1), formula: '=SEQUENCE(2,1)', metadata: { formulaSpill: { version: 1, rows: 2, columns: 1 } } },
    '2:0': { ...createCell(2, 0, 99), metadata: { formulaSpillOwner: { version: 1, sheetId: sheetId ?? sheet.id,
      row: 0, column: 0, rowOffset: offset, columnOffset: 0 } } },
    '0:3': { ...createCell(0, 3, null), formula: '=SUM(A3,A3:A3)' },
  }
  return { book, sheet }
}

test('a foreign or displaced spill child cannot redirect ordinary or spill reads or add a false dependency', () => {
  for (const { book, sheet } of [spillFixture(1), spillFixture(2, 'foreign')]) {
    const graph = createFormulaDependencyGraph(book)
    for (const id of [sheet.id, 'foreign']) assert.ok(!graph.dependents.get(`${id}!0:0`)?.has(`${sheet.id}!0:3`))
    assert.deepEqual(evaluateFormula('=SUM(A3#)', book, sheet.id), error('#REF!'))
    assert.equal(evaluateFormula('=SUM(A3,A3:A3)', book, sheet.id), 0)
  }
})

test('a shortened spill discards its former tail even when the existing anchor value is retained', () => {
  const { book, sheet } = spillFixture(2)
  for (const options of [{}, { initialCalculation: 'whenEmpty' }]) {
    assert.deepEqual(evaluateFormula('=_xlfn.ANCHORARRAY(A3)', book, sheet.id, options), error('#REF!'))
    assert.deepEqual(evaluateFormula('=(A1:A2)#', book, sheet.id, options), error('#VALUE!'))
    const next = recalculateWorkbookFormulas(book, undefined, options).workbook.sheets[0]
    assert.equal(next.cells['2:0'].metadata?.formulaSpillOwner, undefined)
    assert.equal(next.cells['2:0'].value, null)
    assert.equal(next.cells['0:3'].value, 0)
  }
})

test('aggregate areas retain argument order, worksheet identity and independently filtered rows', () => {
  const { scalar, sheet } = fixture()
  assert.equal(scalar('=SUM(Blocks)'), 86)
  assert.equal(scalar('=AVERAGE(Blocks)'), 21.5)
  assert.equal(scalar('=COUNT(Blocks)'), 4)
  assert.equal(scalar('=COUNTA((A1:A3,C1:C3))'), 4)
  assert.equal(scalar('=COUNTBLANK((A1:A3,C1:C3))'), 2)
  assert.equal(scalar("=SUM((A1,'O''Brien'!A1))"), 81)
  assert.equal(scalar('=SUM((A1:A2,A2))'), 35)
  sheet.hiddenRows = [1]
  assert.equal(scalar('=SUBTOTAL(109,Blocks)'), 42)
  assert.equal(scalar('=SUBTOTAL(9,Blocks)'), 86)
  assert.deepEqual(scalar('=OFFSET(Blocks,0,0)'), error('#VALUE!'))
  assert.deepEqual(scalar('=ROWS(Blocks)'), error('#VALUE!'))
})

test('a later area can be a live spill or denied by a read grant', () => {
  const { book, sheet, scalar } = fixture()
  sheet.cells['0:5'] = { ...createCell(0, 5, null), formula: '=SEQUENCE(2)' }
  assert.equal(scalar('=SUM((A1:A2,F1#))'), 26)
  const policy = { canReadRange: (_sheet, range) => range.endCol < 2 }
  assert.deepEqual(evaluateFormula('=SUM(Blocks)', book, sheet.id, policy), error('#REF!'))
  assert.deepEqual(evaluateFormula('=INDEX(Blocks,1,1,1)', book, sheet.id, policy), error('#REF!'))
})

test('counts and criteria include unmaterialized array values in the same calculation', () => {
  const { sheet, scalar } = fixture()
  sheet.cells['0:5'] = { ...createCell(0, 5, null), formula: '=SEQUENCE(2)' }
  assert.equal(scalar('=COUNTBLANK((F1:F4,A1:A3))'), 3)
  assert.equal(scalar('=COUNTA((F1:F4,A1:A3))'), 4)
  assert.equal(scalar('=COUNTIF(F1:F3,2)'), 1)
  assert.equal(scalar('=SUMIF(A1:A2,">0",F1:F2)'), 3)
  assert.equal(scalar('=COUNTBLANK({1,2;3,4})'), 0)
})

test('lexical references preserve addresses in direct, local and native lambda applications', () => {
  const { scalar, sheet, array } = fixture()
  assert.equal(scalar('=LET(source,C2,COLUMN(source)+ROW(source))'), 5)
  assert.equal(scalar('=ROW(LET(source,1,A2))'), 2)
  assert.equal(scalar('=LAMBDA(cell,OFFSET(cell,1,0))(C1)'), 32)
  assert.equal(scalar('=COLUMN(LAMBDA(value,C2)(1))'), 3)
  assert.equal(scalar('=LAMBDA(cell,LAMBDA(copy,ROW(copy))(cell))(C2)'), 2)
  assert.equal(scalar('=LET(fn,LAMBDA(cell,ISREF(cell)),fn(A2))'), true)
  assert.equal(scalar('=ISREF(SEQUENCE(2))'), false)
  assert.equal(scalar('=ISREF(LAMBDA(x,x))'), false)
  assert.equal(scalar('=LAMBDA(block,INDEX(block,2,1,2))(Blocks)'), 32)
  sheet.cells['0:5'] = { ...createCell(0, 5, null), formula: '=SEQUENCE(2,1,20)' }
  assert.deepEqual(array('=_xlfn.LET(_xlpm.ptr,F1,_xlfn.ANCHORARRAY(_xlpm.ptr))').values, [20, 21])
  assert.deepEqual(array('=LAMBDA(ptr,ptr#)(F1)').values, [20, 21])
  assert.equal(scalar('=ISBLANK(F2)'), false)
})

test('dependency graph follows unqualified named functions through nested calls and excludes lexical shadows', () => {
  const { book, sheet } = fixture()
  book.metadata.definedNames.push({ name: 'PriceFn', refersTo: '=LAMBDA(units,units*SUM(Blocks))' },
    { name: 'TotalFn', refersTo: '=LAMBDA(units,PriceFn(units)+D1)' })
  sheet.cells['1:5'] = { ...createCell(1, 5, null), formula: '=TotalFn(A1)' }
  sheet.cells['2:5'] = { ...createCell(2, 5, null), formula: '=LET(PriceFn,LAMBDA(x,x),PriceFn(D1))' }
  const graph = createFormulaDependencyGraph(book, { dynamicFallback: false })
  const [nested, shadow] = [...graph.dependencies.values()]
  assert.equal(nested.filter(ref => ref.kind === 'range').length, 2)
  assert.ok(nested.some(ref => ref.kind === 'cell' && ref.column === 3))
  assert.equal(shadow.length, 1)
  assert.equal(shadow[0].column, 3)
})

test('whenEmpty retains a known child without inferring an unrecorded rectangle', () => {
  const { book, sheet } = spillFixture(2)
  const options = { initialCalculation: 'whenEmpty' }
  delete sheet.cells['0:0'].metadata.formulaSpill
  assert.equal(evaluateFormula('=A3', book, sheet.id, options), 99)
  assert.deepEqual(evaluateFormula('=SUM(A1#)', book, sheet.id, options), error('#REF!'))
  const next = recalculateWorkbookFormulas(book, undefined, options).workbook.sheets[0]
  assert.equal(next.cells['2:0'].value, 99)
  assert.equal(next.cells['0:3'].value, 198)
  sheet.cells['0:0'].metadata.formulaSpillBlocked = sheet.cells['0:0'].formula
  assert.equal(evaluateFormula('=SUM(A3)', book, sheet.id, options), 0)
})

test('retained array views cannot borrow the owner marker of another anchor', () => {
  const { book, sheet } = spillFixture(2)
  sheet.cells['0:0'].metadata.formulaSpill.rows = 3
  sheet.cells['1:0'] = { ...createCell(1, 0, 20), formula: '=SEQUENCE(2)' }
  Object.assign(sheet.cells['2:0'].metadata.formulaSpillOwner, { row: 1, rowOffset: 1 })
  const options = { initialCalculation: 'whenEmpty' }
  assert.deepEqual(evaluateFormula('=SUM(A1#)', book, sheet.id, options), error('#REF!'))
  assert.equal(evaluateFormula('=A3', book, sheet.id, options), 99)
})


test('conditional targets expand from a single reference, including lexical references and criteria broadcasts', () => {
  const { book, sheet, scalar, array } = fixture()
  assert.equal(scalar('=SUMIF(A1:A2,">0",C1)'), 63)
  assert.equal(scalar('=AVERAGEIF(A1:A2,">0",C1)'), 31.5)
  assert.equal(scalar('=LET(ptr,C1,SUMIF(A1:A2,A2,ptr))'), 32)
  assert.equal(scalar('=SUMIFS(C1,A1,A1)'), 31)
  assert.deepEqual(array('=SUMIF(A1:A2,{11,12},C1)').values, [31, 32])
  assert.deepEqual(scalar('=SUMIFS(C1,A1:A2,">0")'), error('#VALUE!'))
  assert.deepEqual(scalar('=SUMIF(A1:A2,">0",C1048576)'), error('#REF!'))
  assert.deepEqual(scalar('=SUMIF(Blocks,">0",D1)'), error('#VALUE!'))
  assert.deepEqual(evaluateFormula('=SUMIF(A1:A2,">100",C1)', book, sheet.id, {
    canReadRange: (_, range) => range.endCol < 2 || range.endRow < 1,
  }), error('#REF!'))
})

test('whole-column conditional aggregates count blank intersections and live children by relative offset', () => {
  const { sheet, scalar } = fixture()
  sheet.cells['3:2'] = createCell(3, 2, 99)
  sheet.cells['0:5'] = { ...createCell(0, 5, null), formula: '=SEQUENCE(3)' }
  assert.equal(scalar('=COUNTIF(A:A,"")'), 1048574)
  assert.equal(scalar('=COUNTIFS(A:A,"",C:C,"")'), 1048573)
  assert.equal(scalar('=COUNTIFS(A:A,"",F:F,">1")'), 1)
  assert.equal(scalar('=SUMIF(A:A,"",C1)'), 99)
  assert.equal(scalar('=SUMIF(A:A,">0",F1)'), 3)
  assert.equal(scalar('=AVERAGEIF(F:F,">0",C1)'), 31.5)
})


test('explicitly scoped named functions retain their declaring sheet through nested calls and INDIRECT', () => {
  const { book, sheet, scalar } = fixture()
  book.metadata.definedNames.push({ name: 'LocalQuote', localSheetId: 1, refersTo: '=LAMBDA(units,AddTax(units)+INDIRECT("A1"))' },
    { name: 'Series', refersTo: '=LAMBDA(size,SEQUENCE(size))' })
  assert.equal(scalar("='O''Brien'!LocalQuote(A1)"), 151)
  assert.equal(scalar('=AddTax(A1)'), 12)
  sheet.cells['0:5'] = { ...createCell(0, 5, null), formula: '=Series(3)' }
  assert.equal(scalar('=SUM(F2:F3)'), 5)
})

test('INDIRECT resolves only single pointers for spill suffixes and protects the expanded range', () => {
  const { book, sheet, scalar } = fixture()
  sheet.cells['0:5'] = { ...createCell(0, 5, null), formula: '=SEQUENCE(3)' }
  book.metadata.definedNames.push({ name: 'Pointer', refersTo: '=Data!$F$1' })
  for (const text of ['F1#', 'Pointer#', 'Data!Pointer#']) assert.equal(scalar(`=SUM(INDIRECT("${text}"))`), 6)
  assert.equal(scalar('=SUM(INDIRECT("R1C6#",FALSE))'), 6)
  for (const text of ['F1##', 'F1:F3#', 'OFFSET(F1,0,0)#', '1+1#']) assert.deepEqual(scalar(`=INDIRECT("${text}")`), error('#REF!'))
  assert.deepEqual(evaluateFormula('=SUM(INDIRECT("Pointer#"))', book, sheet.id, { canReadRange: (_, r) => r.endRow < 2 }), error('#REF!'))
})

test('AREAS and implicit intersection do not expose synthetic or inaccessible rectangles', () => {
  const { book, sheet, scalar } = fixture()
  assert.equal(scalar('=AREAS(A1)'), 1)
  assert.deepEqual(scalar('=AREAS(Missing!A1)'), error('#REF!'))
  assert.deepEqual(scalar('=AREAS(SEQUENCE(2))'), error('#VALUE!'))
  assert.deepEqual(scalar('=AREAS(LAMBDA(x,x))'), error('#VALUE!'))
  assert.deepEqual(scalar('=@Blocks'), error('#VALUE!'))
  assert.deepEqual(scalar('=@LAMBDA(x,x)'), error('#CALC!'))
  assert.deepEqual(evaluateFormula('=AREAS(C1:C2)', book, sheet.id, { canReadRange: () => false }), error('#REF!'))
})

test('a scalar lexical result in a merge is not a spill and an obsolete owner yields to a live array', () => {
  const { book, sheet } = fixture()
  sheet.mergedRanges.push({ startRow: 2, endRow: 2, startCol: 4, endCol: 5 })
  sheet.cells['2:4'] = { ...createCell(2, 4, null), formula: '=LET(ptr,A1,ptr)' }
  const output = recalculateWorkbookFormulas(book).workbook.sheets[0].cells['2:4']
  assert.equal(output.value, 11)
  assert.equal(output.metadata?.formulaSpill, undefined)
  const stale = spillFixture(2)
  delete stale.sheet.cells['0:0'].metadata.formulaSpill
  stale.sheet.cells['1:0'] = { ...createCell(1, 0, null), formula: '=SEQUENCE(2,1,5)' }
  assert.equal(evaluateFormula('=A3', stale.book, stale.sheet.id, { initialCalculation: 'whenEmpty' }), 6)
})
