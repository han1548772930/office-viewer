import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { encodeCustomCall, decodeCustomCall } from '../src/compute/formula-custom-codec.ts'
import { createFormulaRecalculationSession, evaluateFormula, evaluateFormulaArray, createFormulaDependencyGraph, recalculateWorkbookFormulas } from '../src/features/formula/formula-engine.ts'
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

async function roundTripCallback(expression) {
  const { book, sheet } = fixture()
  book.metadata.definedNames.push({ name: 'ReadLocal', localSheetId: 1, refersTo: '=LAMBDA(x,INDIRECT("A1")+x)' })
  let call
  const result = evaluateFormula(expression, book, sheet.id, {
    customFunctions: [{ id: 7, name: 'RUNTEST', asynchronous: false }],
    customKernel: input => { call = input; return 1 },
  })
  assert.equal(result, 1)
  const transport = [1048576, () => {}, async () => {}]
  const packet = structuredClone(await encodeCustomCall(call, ...transport))
  const decoded = await decodeCustomCall(packet, ...transport)
  const run = (options = {}, descriptor = decoded.arguments[0]) => {
    const session = createFormulaRecalculationSession(book, undefined, options)
    const value = session.evaluateLambda(descriptor, [5], decoded.sheetId, decoded.formulaCell, 'callback')
    return value?.kind === 'array' ? value.values[0] : value
  }
  return { packet, run, decoded, transport }
}

test('custom callback packets retain root, captured and inline function declaration sheets', async () => {
  for (const expression of ["=RUNTEST('O''Brien'!ReadLocal)", "=LET(fn,'O''Brien'!ReadLocal,RUNTEST(LAMBDA(x,fn(x))))",
    "=RUNTEST(LAMBDA(x,'O''Brien'!ReadLocal(x)))"]) {
    const { run, decoded } = await roundTripCallback(expression)
    assert.equal(run(), 75)
    assert.deepEqual(run({}, { ...decoded.arguments[0], sheetId: 'removed' }), error('#REF!'))
  }
})

test('custom closures preserve area order and reject unreadable or malformed secondary addresses', async () => {
  const { run, packet, transport } = await roundTripCallback('=LET(parts,Blocks,RUNTEST(LAMBDA(x,INDEX(parts,2,1,2)+AREAS(parts)+x)))')
  assert.equal(run(), 39)
  assert.deepEqual(run({ canReadRange: (_, range) => range.startCol !== 2 }), error('#REF!'))
  const captured = packet.arguments[0].captures[0].value
  const area = captured.additionalAreas[0]
  captured.additionalAreas = Array(255).fill(area)
  await assert.rejects(decodeCustomCall(packet, ...transport))
  captured.additionalAreas = [area]
  area.reference.end.column = 16384
  await assert.rejects(decodeCustomCall(packet, ...transport))
})

test('conditional aggregates distinguish worksheet references, calculated arrays and blank criterion references', () => {
  const { sheet, scalar, array } = fixture()
  for (const source of ['=COUNTIF({11;12},11)', '=SUMIF(A1:A2,11,{3;4})', '=COUNTIFS(SEQUENCE(2),1)',
    '=AVERAGEIF({11;12},11,C1)', '=SUMIFS({3;4},A1:A2,11)', '=AVERAGEIFS(A1:A2,{1;2},1)']) {
    assert.deepEqual(scalar(source), error('#VALUE!'), source)
  }
  sheet.cells['0:4'] = createCell(0, 4, 0)
  sheet.cells['1:4'] = createCell(1, 4, 11)
  sheet.cells['1:5'] = createCell(1, 5, 11)
  assert.equal(scalar('=COUNTIF(E1:E2,F1)'), 1)
  assert.deepEqual(array('=COUNTIF(E1:E2,F1:F2)').values, [1, 1])
  assert.equal(scalar('=SUMIF(INDEX(A1:A2,0,1),11,C1)'), 31)
})

test('external cached name unions bind all areas and aliases in the external declaration scope', () => {
  const { book, scalar } = fixture()
  book.externalLinks = { links: [{ relationships: [], sheetNames: ['Data', 'Second'], definedNames: [
    { name: 'Blocks', refersTo: '=Data!FirstBlock,Data!$C$1:$C$2' },
    { name: 'FirstBlock', sheetId: 0, refersTo: '=$A$1:$A$2' },
    { name: 'FirstBlock', refersTo: '=Second!$A$1' },
    { name: 'Alias', refersTo: '=Blocks' },
    { name: 'Cycle', refersTo: '=Cycle' },
    { name: 'NotLocal', refersTo: '=Rate' },
    { name: 'Foreign', refersTo: '=[2]Data!A1' },
  ], sheets: [{ sheetId: 0, cells: [[0,0,5],[1,0,6],[0,2,8],[1,2,9]].map(([row,col,value]) => ({ row,col,kind:'n',value:String(value) })) },
    { sheetId: 1, cells: [{ row: 0, col: 0, kind: 'n', value: '76' }] }] }] }
  assert.equal(scalar('=AREAS([1]Alias)'), 2)
  assert.equal(scalar('=INDEX([1]Blocks,2,1,2)'), 9)
  assert.equal(scalar('=SUM(INDEX([1]Alias,0,1,1))'), 11)
  assert.equal(scalar('=[1]FirstBlock'), 76)
  assert.deepEqual(scalar('=[1]Cycle'), error('#CIRCULAR!'))
  assert.deepEqual(scalar('=[1]NotLocal'), error('#NAME?'))
  assert.deepEqual(scalar('=[1]Foreign'), error('#REF!'))
})


test('cached expressions resolve arithmetic, computed area endpoints and arrays entirely inside the external slot', () => {
  const { book, sheet, scalar, array } = fixture()
  book.externalLinks = { links: [{ relationships: [], sheetNames: ['Data'], definedNames: [
    { name: 'Base', sheetId: 0, refersTo: '=$A$1' },
    { name: 'Rate', refersTo: '=-2' },
    { name: 'Computed', refersTo: '=SUM(Data!Base:OFFSET(Data!Base,1,0))*Rate' },
    { name: 'Area', refersTo: '=INDEX((Data!$A$1:$A$2,Data!$C$1:$C$2),0,1,2)' },
    { name: 'ArrayValue', refersTo: '=Area+{1;2}' },
    { name: 'Other', refersTo: '=IF(1=1,Computed,Missing)' },
    { name: 'NoCallback', refersTo: '=AddTax(10)' },
    { name: 'NoLocal', refersTo: '=INDIRECT("Data!A1")' },
  ], sheets: [{ sheetId: 0, cells: [[0,0,5],[1,0,6],[0,2,8],[1,2,9]].map(([row,col,value]) => ({ row,col,kind:'n',value:String(value) })) }] }] }
  assert.equal(scalar('=[1]Computed'), -22)
  assert.equal(scalar('=[1]Other'), -22)
  assert.equal(scalar('=SUM([1]Area)'), 17)
  assert.deepEqual(array('=[1]ArrayValue').values, [9, 11])
  assert.deepEqual(scalar('=[1]NoCallback'), error('#NAME?'))
  assert.equal(scalar('=[1]NoLocal'), 5)
  assert.deepEqual(evaluateFormula('=[1]Area', book, sheet.id, { canReadRange: (_, range) => range.startCol !== 2 }), error('#REF!'))
  assert.equal(evaluateFormula('=[1]Computed', book, sheet.id, {
    customFunctions: [{ name: 'SUM', id: 'caller-sum' }], customKernel() { throw new Error('unexpected caller dispatch') },
  }), -22)
})


test('INDIRECT follows the cached declaration and denies missing, recursive or cross-slot targets', () => {
  const { book, sheet, scalar } = fixture()
  book.externalLinks = { links: [{ relationships: [], sheetNames: ['Data'], definedNames: [
    { name: 'Local', sheetId: 0, refersTo: '=INDIRECT("A"&B1)' },
    { name: 'Area', refersTo: '=INDIRECT("Data!R1C1:R2C1",0)' },
    { name: 'Alias', refersTo: '=INDIRECT("Data!Local")' },
    { name: 'Foreign', refersTo: '=INDIRECT("[2]Data!A1")' },
    { name: 'Missing', refersTo: '=INDIRECT("A1")' },
    { name: 'Cycle', refersTo: '=INDIRECT("Cycle")' },
  ], sheets: [{ sheetId: 0, cells: [[0,0,55],[1,0,66],[0,1,2]].map(([row,col,value]) => ({ row,col,kind:'n',value:String(value) })) }] }] }
  assert.equal(scalar('=[1]Data!Local'), 66)
  assert.equal(scalar('=[1]Alias'), 66)
  assert.equal(scalar('=SUM([1]Area)'), 121)
  assert.deepEqual(scalar('=[1]Missing'), error('#REF!'))
  assert.deepEqual(scalar('=[1]Foreign'), error('#REF!'))
  assert.deepEqual(scalar('=[1]Cycle'), error('#CIRCULAR!'))
  assert.deepEqual(evaluateFormula('=[1]Alias', book, sheet.id, { canReadRange: (_, r) => r.startRow !== 1 }), error('#REF!'))
})


function cachedClosures(book) {
  book.externalLinks = { links: [{ sheetNames: ['Data'], relationships: [], definedNames: [
    { name: 'Rate', refersTo: '=3' },
    { name: 'Scale', sheetId: 0, refersTo: '=_xlfn.LAMBDA(_xlpm.amount,SUM(_xlpm.amount,INDIRECT("A1"))*Rate)' },
    { name: 'Apply', sheetId: 0, refersTo: '=LET(rate,Rate+1,fn,LAMBDA(item,Scale(item)+rate),fn(A2))' },
    { name: 'Inline', refersTo: '=LAMBDA(x,LET(y,x*2,y+Rate))(5)' },
    { name: 'Series', sheetId: 0, refersTo: '=MAP(A1:A2,LAMBDA(item,Scale(item)))' },
    { name: 'Absolute', refersTo: '=ABS({-1;-2})' },
    { name: 'Blocks', sheetId: 0, refersTo: '=LET(parts,(A1:A2,C1:C2),INDEX(parts,0,1,2))' },
    { name: 'RowsOfBlocks', refersTo: '=ROW(Data!Blocks)' },
    { name: 'NoOrigin', refersTo: '=ROW()' },
    { name: 'CallLocal', refersTo: '=AddTax(2)' },
    { name: 'Recursion', refersTo: '=Recursion(2)' },
  ], sheets: [{ sheetId: 0, cells: [[0,0,7],[1,0,8],[0,2,9],[1,2,10]].map(([row,col,value]) => ({ row,col,kind:'n',value:String(value) })) }] }] }
}

test('cached LET, native LAMBDA calls and array helpers keep the declaring slot and lexical variables', () => {
  const { book, sheet, scalar, array } = fixture()
  cachedClosures(book)
  assert.equal(scalar('=LET(rate,1000,[1]Data!Apply)'), 49)
  assert.equal(scalar('=[1]Inline'), 13)
  assert.equal(scalar('=[1]Data!Scale(5)'), 36)
  assert.deepEqual(scalar('=[1]Series'), error('#NAME?'))
  assert.deepEqual(array('=[1]Data!Series').values, [42, 45])
  assert.deepEqual(array('=[1]Data!Blocks').values, [9, 10])
  assert.deepEqual(array('=[1]RowsOfBlocks').values, [1, 2])
  assert.deepEqual(scalar('=[1]NoOrigin'), error('#REF!'))
  assert.deepEqual(scalar('=[1]CallLocal'), error('#NAME?'))
  assert.deepEqual(scalar('=[1]Recursion'), error('#CIRCULAR!'))
  assert.deepEqual(evaluateFormulaArray('=[1]Absolute', book, sheet.id, {
    customFunctions: [{ name: 'ABS', id: 14, asynchronous: false }],
    customKernel() { throw new Error('caller callback must not be dispatched during broadcasting') },
  }).values, [1, 2])
})

test('cached lambda bodies retain local arguments and dynamic external references across the Worker codec', async () => {
  const { book, sheet } = fixture()
  cachedClosures(book)
  let call
  assert.equal(evaluateFormula('=LET(rate,1000,RUNTEST([1]Data!Scale))', book, sheet.id, {
    customFunctions: [{ id: 8, name: 'RUNTEST', asynchronous: false }],
    customKernel(input) { call = input; return 1 },
  }), 1)
  const transport = [1048576, () => {}, async () => {}]
  const packet = structuredClone(await encodeCustomCall(call, ...transport))
  const decoded = await decodeCustomCall(packet, ...transport)
  for (const allowed of [true, false]) {
    const session = createFormulaRecalculationSession(book, undefined, { canReadRange: () => allowed })
    const result = session.evaluateLambda(decoded.arguments[0], [5], decoded.sheetId, decoded.formulaCell, 'callback')
    assert.deepEqual(result?.kind === 'array' ? result.values[0] : result, allowed ? 36 : error('#REF!'))
  }
})

test('native external dates use the evaluating calendar without aliasing cached projections or mutating raw ISO values', () => {
  const { book, scalar } = fixture()
  const dates = ['1904-01-01T12:00:00', '1900-02-29T06:00:00', '1900-03-01T01:00:00+02:00',
    '2023-02-29', '1904-01-01T12:30:30.125Z', '1904-01-01T12:00:00+14:03']
  book.externalLinks = { links: [{ relationships: [], sheetNames: ['Data'], definedNames: [
    { name: 'Parts', sheetId: 0, refersTo: '=YEAR(A1)+MONTH(A1)+DAY(A1)' },
  ], sheets: [{ sheetId: 0, cells: dates.map((value, row) => ({ row, col: 0, kind: 'd', value })) }] }] }
  const before = structuredClone(book.externalLinks)
  book.date1904 = false
  assert.equal(scalar('=[1]Data!A1'), 1462.5)
  assert.equal(scalar('=[1]Data!A2'), 60.25)
  assert.equal(scalar('=[1]Data!A3'), 59 + 23 / 24)
  assert.deepEqual(scalar('=[1]Data!A4'), error('#VALUE!'))
  assert.deepEqual(scalar('=[1]Data!A6'), error('#VALUE!'))
  book.date1904 = true
  assert.equal(scalar('=[1]Data!A1'), 0.5)
  assert.equal(scalar('=[1]Data!A5'), 45030.125 / 86400)
  assert.equal(scalar('=[1]Data!Parts'), 1906)
  assert.deepEqual(scalar('=[1]Data!A2'), error('#VALUE!'))
  assert.deepEqual(book.externalLinks, before)
})

test('cached named LAMBDA recursion stays lazy, slot-scoped and finite across a Worker callback', async () => {
  const { book, sheet, scalar } = fixture()
  cachedClosures(book)
  book.externalLinks.links[0].definedNames.push(
    { name: 'Factor', sheetId: 0, refersTo: '=LAMBDA(n,IF(n<=1,1,n*Factor(n-1)))' },
    { name: 'EvenStep', refersTo: '=LAMBDA(n,IF(n<=0,1,OddStep(n-1)))' },
    { name: 'OddStep', refersTo: '=LAMBDA(n,IF(n<=0,0,EvenStep(n-1)))' },
    { name: 'Endless', refersTo: '=LAMBDA(n,Endless(n))' })
  assert.equal(scalar('=LET(Factor,LAMBDA(n,0),[1]Data!Factor(5))'), 120)
  assert.equal(scalar('=[1]EvenStep(5)'), 0)
  assert.equal(scalar('=[1]EvenStep(6)'), 1)
  assert.deepEqual(scalar('=[1]Endless(2)'), error('#NUM!'))
  assert.deepEqual(scalar('=[1]Recursion'), error('#CIRCULAR!'))
  let call
  evaluateFormula('=RUNTEST([1]Data!Factor)', book, sheet.id, {
    customFunctions: [{ id: 9, name: 'RUNTEST', asynchronous: false }], customKernel(input) { call = input; return 0 },
  })
  const transport = [1048576, () => {}, async () => {}]
  const decoded = await decodeCustomCall(structuredClone(await encodeCustomCall(call, ...transport)), ...transport)
  const session = createFormulaRecalculationSession(book)
  const result = session.evaluateLambda(decoded.arguments[0], [4], decoded.sheetId, decoded.formulaCell, 'recursive')
  assert.equal(result?.kind === 'array' ? result.values[0] : result, 24)
})


test('external recursion can cross LET and alias declarations but never an eager circular binding', async () => {
  const { book, sheet, scalar } = fixture()
  cachedClosures(book)
  book.externalLinks.links[0].definedNames.push(
    { name: 'AddSteps', sheetId: 0, refersTo: '=LET(increment,A1,LAMBDA(n,IF(n<=0,0,increment+AddSteps(n-1))))' },
    { name: 'Forward', refersTo: '=Definition' },
    { name: 'Definition', refersTo: '=LAMBDA(n,IF(n<=0,1,n*Forward(n-1)))' },
    { name: 'Eager', refersTo: '=LET(seed,Eager(0),LAMBDA(n,n+seed))' },
    { name: 'EagerInBody', refersTo: '=LAMBDA(n,BadBinding)' },
    { name: 'BadBinding', refersTo: '=BadBinding+1' })
  assert.equal(scalar('=LET(increment,80,[1]Data!AddSteps(3))'), 21)
  assert.equal(scalar('=[1]Forward(5)'), 120)
  assert.deepEqual(scalar('=[1]Eager(2)'), error('#CIRCULAR!'))
  assert.deepEqual(scalar('=[1]EagerInBody(1)'), error('#CIRCULAR!'))
  let call
  evaluateFormula('=RUNTEST([1]Data!AddSteps)', book, sheet.id, {
    customFunctions: [{ id: 10, name: 'RUNTEST', asynchronous: false }], customKernel(input) { call = input; return 0 },
  })
  const transport = [1048576, () => {}, async () => {}]
  const decoded = await decodeCustomCall(structuredClone(await encodeCustomCall(call, ...transport)), ...transport)
  const session = createFormulaRecalculationSession(book)
  const result = session.evaluateLambda(decoded.arguments[0], [3], decoded.sheetId, decoded.formulaCell, 'indirect')
  assert.equal(result?.kind === 'array' ? result.values[0] : result, 21)
})

test('external implicit intersection accepts fixed scalars and computed arrays without borrowing the caller row', () => {
  const { book, sheet, scalar } = fixture()
  cachedClosures(book)
  book.externalLinks.links[0].definedNames.push(
    { name: 'OnlyCell', sheetId: 0, refersTo: '=@A1' },
    { name: 'OnlyArray', refersTo: '=@SEQUENCE(2,1,9)' },
    { name: 'NeedsOrigin', sheetId: 0, refersTo: '=@(A1:A2)' },
    { name: 'WithInput', refersTo: '=LAMBDA(n,@n)' })
  assert.equal(scalar('=[1]Data!OnlyCell'), 7)
  assert.equal(scalar('=[1]OnlyArray'), 9)
  assert.equal(scalar('=[1]WithInput(6)'), 6)
  sheet.cells['1:5'] = { ...createCell(1, 5, null), formula: '=[1]Data!NeedsOrigin' }
  const recalculated = recalculateWorkbookFormulas(book).workbook
  assert.equal(recalculated.sheets[0].cells['1:5'].value, '#REF!')
  assert.equal(sheet.cells['1:5'].value, null)
})


test('Worker callbacks rebind each captured external reference and reject slot drift or lost access', async () => {
  const { book, sheet } = fixture()
  cachedClosures(book)
  book.externalLinks.links[0].definedNames.push({ name: 'BlockReader', sheetId: 0,
    refersTo: '=LET(blocks,(A1:A2,C1:C2),LAMBDA(k,SUM(INDEX(blocks,0,1,k))))' })
  let call
  evaluateFormula('=RUNTEST([1]Data!BlockReader)', book, sheet.id, {
    customFunctions: [{ id: 11, name: 'RUNTEST', asynchronous: false }], customKernel(input) { call = input; return 0 },
  })
  const transport = [1048576, () => {}, async () => {}]
  const decoded = await decodeCustomCall(structuredClone(await encodeCustomCall(call, ...transport)), ...transport)
  const captured = decoded.arguments[0].captures.find(entry => entry.name === 'BLOCKS').value
  assert.equal(captured.additionalAreas.length, 1)
  const run = (lambda, k, allow = true) => {
    const session = createFormulaRecalculationSession(book, undefined, {
      canReadRange: (_sheet, range) => allow || range.startCol < 2,
    })
    const output = session.evaluateLambda(lambda, [k], decoded.sheetId, decoded.formulaCell, 'areas')
    return output?.kind === 'array' ? output.values[0] : output
  }
  assert.equal(run(decoded.arguments[0], 1), 15)
  assert.equal(run(decoded.arguments[0], 2), 19)
  assert.deepEqual(run(decoded.arguments[0], 2, false), error('#REF!'))
  const rebound = structuredClone(decoded.arguments[0])
  rebound.captures[0].value.additionalAreas[0].sheetId = sheet.id
  assert.deepEqual(run(rebound, 2), error('#REF!'))
  const stale = structuredClone(decoded.arguments[0])
  stale.captures[0].value.additionalAreas[0].reference.end.sheetName = '[1]Other'
  assert.deepEqual(run(stale, 2), error('#REF!'))
  book.externalLinks = structuredClone(book.externalLinks)
  book.externalLinks.links[0].sheetNames[0] = 'Replaced'
  assert.deepEqual(run(decoded.arguments[0], 1), error('#REF!'))
})

test('cached external array pipelines select, order and reshape only the declared slot', () => {
  const { book, sheet, scalar, array } = fixture()
  cachedClosures(book)
  const definitions = [
    ['SortedPairs', '=SORTBY(HSTACK(A1:A2,C1:C2),C1:C2,-1)'],
    ['Picked', '=VSTACK(TAKE(CHOOSECOLS(SortedPairs,2,1),1),DROP(SortedPairs,1))'],
    ['Reshaped', '=WRAPROWS(TOCOL(SortedPairs,0,TRUE),3,99)'],
    ['Tail', '=TOROW(EXPAND(CHOOSEROWS(SortedPairs,-1),2,2,99))'],
    ['Locate', '=XMATCH(8,A1:A2)'], ['Mapped', '=XLOOKUP(8,A1:A2,SortedPairs)'],
    ['LookupMissing', '=XLOOKUP(80,A1:A2,C1:C2,99)'], ['LookupTable', '=VLOOKUP(8,HSTACK(A1:A2,C1:C2),2,FALSE)'],
    ['ApplySelf', '=LAMBDA(n,IF(n<=0,1,LET(fn,ApplySelf,fn(n-1)+1)))'],
    ['UseMap', '=LAMBDA(n,IF(n<=0,1,SUM(MAP({1;1},LAMBDA(item,UseMap(n-item))))))'],
  ]
  book.externalLinks.links[0].definedNames.push(...definitions.map(([name, refersTo]) => ({ name, sheetId: 0, refersTo })))
  assert.deepEqual(array('=[1]Data!SortedPairs').values, [8,10,7,9])
  assert.deepEqual(array('=[1]Data!Picked').values, [10,8,7,9])
  assert.deepEqual(array('=[1]Data!Reshaped').values, [8,7,10,9,99,99])
  assert.deepEqual(array('=[1]Data!Tail').values, [7,9,99,99])
  assert.deepEqual(array('=[1]Data!Mapped').values, [7,9])
  assert.equal(scalar('=[1]Data!Locate'), 2)
  assert.equal(scalar('=[1]Data!LookupMissing'), 99)
  assert.equal(scalar('=[1]Data!LookupTable'), 10)
  assert.equal(scalar('=[1]Data!ApplySelf(4)'), 5)
  assert.equal(scalar('=[1]Data!UseMap(3)'), 8)
  assert.equal(evaluateFormula('=[1]Data!Locate', book, sheet.id, {
    customFunctions: [{ name: 'XMATCH', id: 'host-lookup' }], customKernel() { throw new Error('unexpected host lookup') },
  }), 2)
})

test('table and vector lookups resolve calculated matrices and retain the array bounds', () => {
  const { scalar } = fixture()
  assert.equal(scalar('=VLOOKUP(12,HSTACK(A1:A2,C1:C2),2,FALSE)'), 32)
  assert.equal(scalar('=HLOOKUP(12,TRANSPOSE(HSTACK(A1:A2,C1:C2)),2,FALSE)'), 32)
  assert.equal(scalar('=HLOOKUP(12,{11,13;31,33},2,TRUE)'), 31)
  assert.equal(scalar('=MATCH(12,SEQUENCE(2,1,11),0)'), 2)
  assert.deepEqual(scalar('=VLOOKUP(11,HSTACK(A1:A2,C1:C2),3,FALSE)'), error('#REF!'))
  assert.deepEqual(scalar('=HLOOKUP(12,{11,13;31,33},2,FALSE)'), error('#N/A'))
})


test('VLOOKUP selects a block of columns only for a single key and mode, including in cached external names', () => {
  const { book, sheet, array, scalar } = fixture()
  const lookup = '=VLOOKUP(12,HSTACK(A1:A2,C1:C2),{2,1;1,2},FALSE)'
  assert.deepEqual(array(lookup).values, [32,12,12,32])
  assert.deepEqual(scalar('=VLOOKUP(11,A1:C2,{1,4,0},FALSE)'), error('#REF!'))
  assert.deepEqual(scalar('=VLOOKUP(14,A1:C2,0,FALSE)'), error('#N/A'))
  assert.equal(scalar('=VLOOKUP(11,A1:C2,"3.9",FALSE)'), 31)
  assert.deepEqual(array('=VLOOKUP({11;12},A1:C2,{3,1},{0,1})').values, [31,31,32,32])
  assert.deepEqual(array('=VLOOKUP(12,{11,31;13,33},2,{1,0})').values, [31,error('#N/A')])
  assert.deepEqual(array('=HLOOKUP({11;12},{11,12;31,32},{2,1},{0,1})').values, [31,32])
  assert.deepEqual(scalar('=HLOOKUP(10,{11,12;31,32},5,FALSE)'), error('#N/A'))
  cachedClosures(book)
  book.externalLinks.links[0].definedNames.push({ name: 'PickedColumns', sheetId: 0, refersTo: '=VLOOKUP(8,A1:C2,{3,1},FALSE)' })
  assert.deepEqual(array('=[1]Data!PickedColumns').values, [10,8])
  sheet.cells['3:5'] = { ...createCell(3, 5, null), formula: lookup }
  sheet.cells['5:5'] = { ...createCell(5, 5, null), formula: '=SUM(F4#)' }
  const cells = recalculateWorkbookFormulas(book).workbook.sheets[0].cells
  assert.deepEqual(['3:5','3:6','4:5','4:6','5:5'].map(key => cells[key].value), [32,12,12,32,88])
})

test('exact table lookups distinguish empty keys, zero and empty results, MATCH returns the nearest descending candidate', () => {
  const { sheet, scalar, array } = fixture()
  sheet.cells['1:1'] = createCell(1, 1, 0)
  assert.equal(scalar('=VLOOKUP(F1,B1:C2,2,FALSE)'), 32)
  assert.equal(scalar('=VLOOKUP(11,A1:B2,2,FALSE)'), 0)
  assert.equal(scalar('=HLOOKUP(31,C1:D3,3,FALSE)'), 0)
  assert.equal(scalar('=MATCH(F1,B1:B2,0)'), 2)
  assert.deepEqual(scalar('=MATCH("",B1:B2,0)'), error('#N/A'))
  assert.equal(scalar('=MATCH(5,{7,6,3,2},-1)'), 2)
  assert.deepEqual(array('=MATCH({2;6;7},{7,6,3,2},0)').values, [4,2,1])
  assert.deepEqual(scalar('=MATCH(5,{2,3,6,7},)'), error('#N/A'))
  assert.equal(scalar('=MATCH(5,{2,3,6,7})'), 2)
})

test('approximate lookup bisects each type in source order, retaining original result offsets', () => {
  const { scalar, array } = fixture()
  assert.equal(scalar('=VLOOKUP(4,{1,10;4,20;4,30;4,40;7,50},2)'), 30)
  assert.equal(scalar('=VLOOKUP(4,{1,10;4,20;4,30;4,40;7,50},2,FALSE)'), 20)
  assert.equal(scalar('=HLOOKUP(6,{1,9,4,6,8;10,90,40,60,80},2)'), 60)
  assert.deepEqual(array('=VLOOKUP({4;"4"},{1,10;"2",20;4,40;"5",50},2)').values, [40,20])
  assert.equal(scalar('=VLOOKUP(11,A1:B2,2)'), 0)
  assert.equal(scalar('=MATCH(5,{4,1,3},1)'), 1)
  assert.equal(scalar('=MATCH(5,{6,6,9},-1)'), 2)
  assert.equal(scalar('=MATCH(6,{6,6,9},-1)'), 1)
})

function externalDirectory(book) {
  cachedClosures(book)
  const link = book.externalLinks.links[0]
  link.sheetNames = ['Front', 'Data', 'Last Page']
  link.sheets[0].sheetId = 1
  link.definedNames = [
    { name: 'CountTabs', refersTo: '=SHEETS()' },
    { name: 'Unscoped', refersTo: '=SHEET()' },
    { name: 'Ordinal', sheetId: 1, refersTo: '=SHEET()' },
    { name: 'FromText', refersTo: '=SHEET("last PAGE")' },
    { name: 'FromRef', refersTo: '=SHEET(Data!A1:A2)' },
    { name: 'Missing', refersTo: `=SHEET("O'Brien")` },
    { name: 'Route', sheetId: 1, refersTo: '=CHOOSE(SHEET(),1/0,INDIRECT(ADDRESS(2,1)))' },
    { name: 'Cases', sheetId: 1, refersTo: '=IFS(SHEET()=2,SWITCH(SHEETS(),3,A1,1/0),TRUE,1/0)' },
    { name: 'Catalog', sheetId: 1, refersTo: '=LAMBDA(label,SHEETS()*100+SHEET()*10+SHEET(label))' },
  ]
}

test('sheet information uses the declaring external directory even without cells on other tabs', () => {
  const { book, sheet, scalar } = fixture()
  externalDirectory(book)
  assert.equal(scalar('=SHEETS()'), 2)
  assert.equal(scalar('=SHEET(A1)'), 1)
  assert.deepEqual(scalar('=SHEET({1,2})'), error('#N/A'))
  assert.deepEqual(scalar('=SHEET(1/0)'), error('#DIV/0!'))
  assert.equal(scalar('=[1]CountTabs'), 3)
  assert.equal(scalar('=[1]Data!Ordinal'), 2)
  assert.equal(scalar('=[1]FromText'), 3)
  assert.equal(scalar('=[1]FromRef'), 2)
  assert.equal(scalar('=[1]Data!Route'), 8)
  assert.equal(scalar('=[1]Data!Cases'), 7)
  assert.deepEqual(scalar('=[1]Unscoped'), error('#REF!'))
  assert.deepEqual(scalar('=[1]Missing'), error('#N/A'))
  assert.deepEqual(evaluateFormula('=[1]FromRef', book, sheet.id, { canReadRange: () => false }), error('#REF!'))
  book.externalLinks = structuredClone(book.externalLinks)
  book.externalLinks.links[0].sheetNames.push('Last page')
  assert.deepEqual(scalar('=[1]FromText'), error('#N/A'))
})

test('Worker sheet information retains the source slot and rechecks the owner after refresh', async () => {
  const { book, sheet } = fixture()
  externalDirectory(book)
  let call
  evaluateFormula('=RUNTEST([1]Data!Catalog)', book, sheet.id, {
    customFunctions: [{ id: 12, name: 'RUNTEST', asynchronous: false }], customKernel(input) { call = input; return 0 },
  })
  const transport = [1048576, () => {}, async () => {}]
  const decoded = await decodeCustomCall(structuredClone(await encodeCustomCall(call, ...transport)), ...transport)
  const run = () => {
    const session = createFormulaRecalculationSession(book)
    const output = session.evaluateLambda(decoded.arguments[0], ['Front'], decoded.sheetId, decoded.formulaCell, 'directory')
    return output?.kind === 'array' ? output.values[0] : output
  }
  assert.equal(run(), 321)
  book.externalLinks = structuredClone(book.externalLinks)
  book.externalLinks.links[0].sheetNames[1] = 'Removed'
  assert.deepEqual(run(), error('#REF!'))
  delete book.externalLinks
  assert.deepEqual(run(), error('#REF!'))
})

async function externalWorkerClosure(expression) {
  const { book, sheet } = fixture()
  cachedClosures(book)
  const link = book.externalLinks.links[0]
  link.relationshipId = 'rId1'
  link.relationships.push({ id: 'rId1', kind: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath', target: 'source.xlsx' })
  link.definedNames.push({ name: 'FrozenRate', sheetId: 0, refersTo: '=LET(saved,Rate,LAMBDA(item,item+saved))' })
  let call
  evaluateFormula(expression, book, sheet.id, {
    customFunctions: [{ id: 13, name: 'RUNTEST', asynchronous: false }], customKernel(input) { call = input; return 0 },
  })
  const transport = [1048576, () => {}, async () => {}]
  const packet = structuredClone(await encodeCustomCall(call, ...transport))
  const decoded = await decodeCustomCall(packet, ...transport)
  const run = () => {
    const session = createFormulaRecalculationSession(book)
    const result = session.evaluateLambda(decoded.arguments[0], [5], decoded.sheetId, decoded.formulaCell, 'cached-rate')
    return result?.kind === 'array' ? result.values[0] : result
  }
  return { book, packet, transport, run }
}

test('Worker callbacks validate cached declarations even after folding to a scalar or nesting in local code', async () => {
  for (const formula of ['=RUNTEST([1]Data!FrozenRate)', '=LET(fn,[1]Data!FrozenRate,RUNTEST(LAMBDA(arg,fn(arg))))',
    '=RUNTEST(LAMBDA(arg,[1]Data!FrozenRate(arg)))', '=RUNTEST(LAMBDA(arg,arg+[1]Rate))']) {
    const { book, run } = await externalWorkerClosure(formula)
    const original = book.externalLinks
    assert.equal(run(), 8, formula)
    book.externalLinks = structuredClone(original)
    assert.equal(run(), 8, formula)
    for (const edit of [link => { link.definedNames[0].refersTo = '=4' }, link => { link.relationships[0].target = 'another.xlsx' },
      link => { link.sheetNames.push('DATA') }, link => { link.opaqueXml = '<externalLink/>' },
      link => { link.definedNames.push({ name: 'RATE', refersTo: '=3' }) }]) {
      book.externalLinks = structuredClone(original)
      edit(book.externalLinks.links[0])
      assert.deepEqual(run(), error('#REF!'), formula)
    }
    book.externalLinks = original
    book.date1904 = !book.date1904
    assert.deepEqual(run(), error('#REF!'), formula)
    book.date1904 = !book.date1904
    delete book.externalLinks
    assert.deepEqual(run(), error('#REF!'), formula)
  }
  const local = await externalWorkerClosure('=RUNTEST(LAMBDA(arg,arg+3))')
  delete local.book.externalLinks
  assert.equal(local.run(), 8)
})

test('local callbacks re-read refreshed cells but never follow replacement files in a captured area or inline range', async () => {
  for (const formula of ['=LET(blocks,([1]Data!A1:A2,[1]Data!C1:C2),RUNTEST(LAMBDA(arg,INDEX(blocks,2,1,2)+arg)))',
    '=RUNTEST(LAMBDA(arg,[1]Data!C2+arg))']) {
    const { book, run, packet, transport } = await externalWorkerClosure(formula)
    assert.equal(run(), 15)
    book.externalLinks = structuredClone(book.externalLinks)
    book.externalLinks.links[0].sheets[0].cells[3].value = '20'
    assert.equal(run(), 25)
    book.externalLinks = structuredClone(book.externalLinks)
    book.externalLinks.links[0].relationships[0].target = 'replacement.xlsx'
    assert.deepEqual(run(), error('#REF!'))
    const lambda = packet.arguments[0]
    if (formula.startsWith('=LET')) {
      const areas = lambda.captures[0].value
      assert.match(areas.externalVersion, /^1900-[0-9a-f]{16}$/u)
      assert.equal(areas.externalVersion, areas.additionalAreas[0].externalVersion)
      areas.additionalAreas[0].externalVersion = 'broken'
    } else lambda.externalBindings.push({ ...lambda.externalBindings[0] })
    await assert.rejects(decodeCustomCall(packet, ...transport))
  }
})

test('Worker codec rejects invalid and non-slot catalog markers inside nested callbacks', async () => {
  const { packet, transport } = await externalWorkerClosure('=LET(fn,[1]Data!FrozenRate,RUNTEST(LAMBDA(arg,fn(arg))))')
  const catalog = packet.arguments[0].captures[0].value.externalCatalog
  assert.equal(catalog.scope, '[1]Data')
  assert.equal(JSON.stringify(packet.arguments).includes('source.xlsx'), false)
  for (const scope of ['Data', '[0]Data', '[1][2]Data', '[1]Data\n']) {
    catalog.scope = scope
    await assert.rejects(decodeCustomCall(packet, ...transport))
  }
  catalog.scope = '[1]Data'
  catalog.version = '1904-00'
  await assert.rejects(decodeCustomCall(packet, ...transport))
})


test('R1C1 INDIRECT resolves only native external slots and uses the formula origin, never a same-named local sheet', () => {
  const { book, sheet, scalar } = fixture()
  cachedClosures(book)
  assert.equal(scalar('=INDIRECT("[1]Data!R2C3",FALSE)'), 10)
  assert.equal(scalar('=SUM(INDIRECT("[1]Data!R2C3:R1C3",0))'), 19)
  assert.equal(scalar('=ROWS(INDIRECT("[1]Data!R1:R2",FALSE))'), 2)
  assert.equal(scalar('=COLUMNS(INDIRECT("[1]Data!C1:C3",FALSE))'), 3)
  const formula = '=INDIRECT("[1]Data!R[-2]C[-1]",FALSE)'
  assert.equal(evaluateFormula(formula, book, sheet.id, { formulaCell: { row: 3, column: 3 } }), 10)
  assert.deepEqual(evaluateFormula(formula, book, sheet.id, { formulaCell: { row: 0, column: 0 } }), error('#REF!'))
  assert.deepEqual(evaluateFormula(formula, book, sheet.id, { formulaCell: { row: 3, column: 3 }, canReadRange: () => false }), error('#REF!'))
  for (const raw of ['[1]Data!R0C1', '[1]Data!R1C16385', '[0]Data!R1C1', '[2]Data!R1C1',
    '[1]Data:Data!R1C1', '[book.xlsx]Data!R1C1', '[1]Missing!R1C1', '[1]Data!R1C1:[2]Data!R2C1']) {
    assert.deepEqual(scalar(`=INDIRECT("${raw}",0)`), error('#REF!'), raw)
  }
  book.externalLinks = structuredClone(book.externalLinks)
  const link = book.externalLinks.links[0]
  link.sheetNames[0] = "O'Brien"
  link.definedNames.push({ name: 'NoOriginR', sheetId: 0, refersTo: '=INDIRECT("RC",FALSE)' },
    { name: 'RC', sheetId: 0, refersTo: '=A1' })
  assert.equal(scalar(`=INDIRECT("'[1]O''Brien'!R1C1",FALSE)`), 7)
  assert.deepEqual(scalar(`='[1]O''Brien'!NoOriginR`), error('#REF!'))
})

test('eager scalar and array lexical slots carry the actual external catalogs across the Worker boundary', async () => {
  for (const [formula, expected] of [
    ['=LET(saved,[1]Rate,RUNTEST(LAMBDA(x,x+saved)))', 8],
    ['=LET(saved,[1]Rate*2,RUNTEST(LAMBDA(x,x+saved)))', 11],
    ['=LET(saved,SUM([1]Data!C1:C2),RUNTEST(LAMBDA(x,x+saved)))', 24],
    ['=LET(saved,[1]Data!A1:A2+1,RUNTEST(LAMBDA(x,x+SUM(saved))))', 22],
    ['=LET(saved,SUM(INDIRECT("[1]Data!"&"A1")),RUNTEST(LAMBDA(x,x+saved)))', 12],
    ['=LAMBDA(saved,RUNTEST(LAMBDA(x,x+saved)))([1]Rate)', 8],
    ['=LET(fn,LAMBDA(saved,RUNTEST(LAMBDA(x,x+saved))),fn([1]Rate))', 8],
    ['=LET(saved,[1]Rate,derived,saved+1,LET(saved,0,RUNTEST(LAMBDA(x,x+derived))))', 9],
    ['=RUNTEST(LAMBDA(x,x+INDIRECT("[1]Data!R2C3",FALSE)))', 15],
    ['=RUNTEST(LAMBDA(x,x+INDIRECT("[1]Data!C"&(x-3))))', 15],
    ['=LET(prefix,"[1]Data!",RUNTEST(LAMBDA(x,x+INDIRECT(prefix&"C"&(x-3)))))', 15],
    ['=LET(prefix,"[1]Data!",RUNTEST(LAMBDA(x,x+INDIRECT(prefix&"C2")+LET(prefix,"ignored",0))))', 15],
    ['=RUNTEST(LAMBDA(x,LET(prefix,"[1]Data!",x+INDIRECT(prefix&"C2"))))', 15],
    ['=LET(prefix,"[1]",RUNTEST(LAMBDA(x,LET(prefix,prefix&"Data!",addr,prefix&"C",x+INDIRECT(addr&(x-3))))))', 15],
    ['=LET(prefix,"[1]Data!",RUNTEST(LAMBDA(x,LAMBDA(prefix,prefix)(x)+INDIRECT(prefix&"C2"))))', 15],
    ['=LET(address,"[1]Data!C2",RUNTEST(LAMBDA(x,x+INDIRECT(address))))', 15],
    ['=RUNTEST(LAMBDA(x,x+INDIRECT(("["&"1]")&"Data!R2C3",FALSE)))', 15],
  ]) {
    const { book, packet, run } = await externalWorkerClosure(formula)
    assert.equal(run(), expected, formula)
    assert.deepEqual(packet.arguments[0].externalBindings.map(entry => entry.slot), [1], formula)
    assert.equal(JSON.stringify(packet.arguments).includes('source.xlsx'), false)
    book.externalLinks = structuredClone(book.externalLinks)
    book.externalLinks.links[0].relationships[0].target = 'different.xlsx'
    assert.deepEqual(run(), error('#REF!'), formula)
  }
})

test('equal-valued local slots, shadowing and lazy skipped branches do not inherit an external identity', async () => {
  for (const formula of ['=LET(saved,IF(FALSE,[1]Rate,3),RUNTEST(LAMBDA(x,x+saved)))',
    '=LET(saved,[1]Rate,LET(saved,3,RUNTEST(LAMBDA(x,x+saved))))',
    '=LET(saved,[1]Rate,LAMBDA(saved,RUNTEST(LAMBDA(x,x+saved)))(3))']) {
    const { book, packet, run } = await externalWorkerClosure(formula)
    assert.equal(packet.arguments[0].externalBindings, undefined, formula)
    delete book.externalLinks
    assert.equal(run(), 8, formula)
  }
})


test('an unknown local or a nested parameter shadows the captured address only inside its own scope', async () => {
  for (const formula of [
    '=LET(addr,"[1]Data!C2",RUNTEST(LAMBDA(x,LET(addr,"A1",IF(FALSE,INDIRECT(addr),x)))))',
    '=LET(addr,"[1]Data!C2",RUNTEST(LAMBDA(x,LAMBDA(addr,IF(FALSE,INDIRECT(addr),x))("A1"))))',
    '=RUNTEST(LAMBDA(x,LET(prefix,"[1]Data!"&x,IF(FALSE,INDIRECT(prefix&"C2"),x))))',
  ]) {
    const { book, packet, run } = await externalWorkerClosure(formula)
    assert.equal(packet.arguments[0].externalBindings, undefined, formula)
    delete book.externalLinks
    assert.equal(run(), 5, formula)
  }
})
