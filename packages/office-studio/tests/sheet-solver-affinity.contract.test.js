import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { proveSolverAffinity } from '../src/features/sheet-workbench/sheet-solver-affinity.ts'
import { readSolverState, solverAffinityWorkBudget, solverMemory } from '../src/compute/solver-protocol.ts'
import { encodeFormulaWorkbook } from '../src/compute/formula-workbook-codec.ts'
import { estimateFormulaRecalculationMemory } from '../src/compute/formula-recalculation-tasks.ts'

function fixture(formula='=3*A1+2*B1+7') {
  const book=createBlankWorkbook(), sheet=book.sheets[0];sheet.id='s';sheet.name='Plan'
  sheet.cells={'0:0':createCell(0,0,0),'0:1':createCell(0,1,0),'0:3':{...createCell(0,3,7),formula}}
  const address=column=>({sheetId:'s',row:0,column})
  return {book,sheet,address,run:options=>proveSolverAffinity(book,[address(0),address(1)],[address(3)],
    {maxWork:200_000,checkpoint:async()=>{},...options})}
}
test('affine arithmetic, constant nonlinear coefficients, LET and fixed numeric branches are structurally certified',async()=>{
  for(const formula of ['=3*A1+2*B1+7','=SIN(1)*A1+B1/2','=LET(weight,3,weight*A1+2*B1+7)',
    '=IF(1<2,3*A1+2*B1,2*A1+B1)','=SUM(A1:B1)+AVERAGE(A1:B1)','=SUMPRODUCT(A1:B1,{3,2})']) {
    assert.deepEqual(await fixture(formula).run(),{proven:true,dependencies:[[0,1]]},formula)
  }
})
test('finite-probe counterexamples and dynamic dependencies stay unproven',async()=>{
  for(const formula of ['=IF(A1>100,100000,A1)','=A1*(A1-1)*(A1-2)*(A1-0.37)*(A1-1.73)',
    '=A1*B1','=1/(A1+1)','=ABS(A1)','=INDIRECT("A1")','=SUMPRODUCT(A1:B1,A1:B1)','=RAND()+A1',
    '=SUM(IF(1<2,A1,"1"))']) {
    const result=await fixture(formula).run();assert.equal(result.proven,false,formula);assert.ok(result.reason)
  }
})
test('names resolve in the existing owner scope and formula dependencies are followed',async()=>{
  const {book,sheet,run}=fixture('=Profit+2*B1')
  sheet.cells['0:2']={...createCell(0,2,0),formula:'=3*A1'}
  sheet.metadata={localDefinedNames:[{name:'Profit',refersTo:'Plan!C1'}]}
  assert.deepEqual(await run(),{proven:true,dependencies:[[0,1]]})
  sheet.cells['0:2'].formula='=IF(A1>100,9999,3*A1)'
  assert.equal((await run()).proven,false)
  sheet.metadata.localDefinedNames[0].refersTo='=Profit'
  assert.equal((await run()).proven,false)
  assert.equal(book.sheets[0],sheet)
})
test('structured ranges and blank changing cells are included without expanding a whole column',async()=>{
  const {book,sheet,run}=fixture('=SUM(Inputs[Cost])')
  delete sheet.cells['0:0'];delete sheet.cells['0:1']
  book.tables=[{id:'input-table',sheetId:'s',name:'Inputs',range:{startRow:0,endRow:2,startCol:0,endCol:1},
    showHeaderRow:false,showTotalsRow:false,styleName:'TableStyleMedium2',columns:[{id:'amount',name:'Amount'},{id:'cost',name:'Cost'}]}]
  assert.deepEqual(await run(),{proven:true,dependencies:[[1]]})
  sheet.cells['0:3'].formula='=SUM(A:A)'
  assert.deepEqual(await run(),{proven:true,dependencies:[[0]]})
  sheet.cells['0:3'].formula='=SUM(A:A)*B1'
  assert.equal((await run()).proven,false)
})
test('a hidden or cyclic dependency, custom override, spill or calendar import is never treated as a numeric constant',async()=>{
  let current=fixture('=A1+C1');current.sheet.cells['0:2']={...createCell(0,2,0),formula:'=D1'}
  assert.equal((await current.run()).proven,false)
  current=fixture('=A1+C1');let reads=0
  Object.defineProperty(current.sheet.cells,'0:2',{get(){reads++;throw new Error('protected read')},enumerable:true})
  assert.equal((await current.run({canReadCell:(_sheet,_row,column)=>column!==2})).proven,false);assert.equal(reads,0)
  current=fixture('=SUM(A1:B1)')
  assert.equal((await current.run({customFunctions:[{id:1,name:'SUM',asynchronous:false}]})).proven,false)
  current=fixture('=A1+C1');current.sheet.cells['0:2']={...createCell(0,2,0),metadata:{formulaSpillOwner:{version:1,sheetId:'s',row:0,column:1,rowOffset:0,columnOffset:1}}}
  assert.equal((await current.run()).proven,false)
  current=fixture();current.sheet.cells['0:3'].metadata={chartDependencyFormulaSource:{version:1,formula:current.sheet.cells['0:3'].formula,date1904:true,dateResult:true}}
  assert.equal((await current.run()).proven,false)
})
test('potential new spill into a blank or range is unproven and large scans yield/cancel',async()=>{
  const {sheet,run}=fixture('=A1+SUM(C1:C1000)')
  sheet.cells['0:2']={...createCell(0,2,0),formula:'=SEQUENCE(3)'}
  assert.equal((await run()).proven,false)
  delete sheet.cells['0:2'];let checkpoints=0
  for(let row=1;row<500;row++)sheet.cells[`${row}:2`]=createCell(row,2,1)
  assert.deepEqual(await run({checkpoint:async()=>{checkpoints++}}),{proven:true,dependencies:[[0]]});assert.ok(checkpoints>2)
  await assert.rejects(run({checkpoint:async()=>{throw new Error('cancelled')}}),/cancelled/)
  assert.equal((await run({maxWork:10})).proven,false)
})
test('unproven state cannot carry a feasible vector and analysis storage participates in the task budget',async()=>{
  const state={status:'linearityUnproven',iteration:0,evaluations:1,feasible:false,objective:null}
  assert.deepEqual(readSolverState(state),state)
  assert.equal(readSolverState({...state,feasible:true,objective:1}),null)
  assert.equal(solverAffinityWorkBudget({params:{sourceCells:1_000_000}}),200_000)
  assert.ok(solverAffinityWorkBudget({params:{sourceCells:0}})>=4096)
  const {book,address}=fixture(),snapshot=await encodeFormulaWorkbook(book,256*1024*1024,()=>{})
  const params={sourceCells:snapshot.values.length,previousCells:0,maxCalculatedCells:1000,userId:'local-user',now:0,randomSeed:1}
  const input={kind:'solver',snapshot,params,options:{changingCells:[address(0),address(1)],constraints:[],optimize:'max',nonNegative:true}}
  const base=estimateFormulaRecalculationMemory({kind:'formulaRecalculation',snapshot,params}),estimate=solverMemory(input)
  assert.equal(estimate.inputBytes,base.inputBytes)
  assert.ok(estimate.estimatedPeakBytes>=base.estimatedPeakBytes+solverAffinityWorkBudget(input)*256+8*1024*1024)
})
