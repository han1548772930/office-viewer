import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { GoalSeekGate } from '../src/compute/goal-seek-gate.ts'
import { calculateSolver } from '../src/compute/solver.worker.ts'
import { encodeFormulaWorkbook, yieldFormulaHost } from '../src/compute/formula-workbook-codec.ts'
import { validateTask, cloneTask, estimateTaskMemory, transferTaskBuffers } from '../src/compute/tasks.ts'
import { readResult } from '../src/compute/guards.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'
import { OfficeComputeClient } from '../src/compute/client.ts'

// Fixed basis fixture checks coefficient construction and ownership only.
// Numerical algorithms are covered separately by Rust and real Worker/WASM drafts.
const budget=256*1024*1024, check=()=>{}
async function task(formula='=3*A1+2*B1+7') {
  const book=createBlankWorkbook();book.id='solver-book';book.sheets[0].id='s'
  book.sheets[0].cells={'0:0':createCell(0,0,1),'0:1':createCell(0,1,1),'0:2':{...createCell(0,2,2),formula:'=A1+B1'},'0:3':{...createCell(0,3,12),formula}}
  const cell=column=>({sheetId:'s',row:0,column}), snapshot=await encodeFormulaWorkbook(book,budget,check)
  return {kind:'solver',snapshot,options:{objective:cell(3),changingCells:[cell(0),cell(1)],optimize:'max',targetValue:0,
    constraints:[{left:cell(2),relation:'<=',right:4},{left:cell(0),relation:'<=',right:2},{left:cell(1),relation:'<=',right:3}],
    nonNegative:true,precision:1e-6,automaticScaling:false,maxIterations:1000,maxTimeSeconds:120},params:{sourceCells:snapshot.values.length,
    previousCells:0,maxCalculatedCells:1000,userId:'local-user',now:0,randomSeed:1}}
}
function binding(context) {
  const stats={freed:0,matrix:null,params:null}, transfer={inputCopies:0,inputBytes:0,outputCopies:0,outputBytes:0,rustBufferClones:0,controlDtoConversions:0,jsonConversions:0}
  const state=()=>{transfer.controlDtoConversions++;return {status:'optimal',iteration:2,feasible:true,objective:17}}
  return {stats,loaded:{memory:new WebAssembly.Memory({initial:1}),module:{compute_yield:yieldFormulaHost,create_linear_program:(matrix,control)=>{
    stats.matrix=[...matrix];stats.params=control.params;transfer.inputCopies++;transfer.inputBytes+=matrix.byteLength;transfer.controlDtoConversions++
    return {state,step:state,copy_solution:()=>{transfer.outputCopies++;transfer.outputBytes+=16;return new Float64Array([2,2])},
      metadata:()=>{transfer.controlDtoConversions++;return {context,transfer:{...transfer}}},free:()=>stats.freed++}
  }}}}
}
test('real formula evaluator extracts affine constants and coefficients; result buffers and metrics survive input transfer',async()=>{
  const input=await task(), original=structuredClone(input), memory=estimateTaskMemory(input), context=createWasmTaskControl('solver','r','solver-book',0)
  validateTask(input,budget);const copy=cloneTask(input);copy.options.constraints[0].right=99;assert.equal(input.options.constraints[0].right,4)
  const fixture=binding(context), result=await calculateSolver(fixture.loaded,input,context,new GoalSeekGate(),check,()=>{})
  assert.deepEqual(fixture.stats.matrix,[3,2,7, 1,1,4, 1,0,2, 0,1,3]);assert.equal(fixture.stats.freed,1)
  assert.deepEqual(input.snapshot,original.snapshot);assert.equal(result.output.state.status,'optimal');assert.deepEqual([...result.output.values],[2,2])
  structuredClone(input,{transfer:transferTaskBuffers(input)})
  assert.ok(readResult({type:'result',context,engineVersion:'fixture',output:result.output,metrics:{...memory,elapsedMs:1,queueMs:0,boundary:result.boundary,
    transport:{inputBytes:memory.inputBytes,inputTransfers:6,outputBytes:16,outputTransfers:1,structuredResultMessages:1}}},
    {requestId:'r',documentId:'solver-book',modelRevision:0},context,input,memory,original.params.sourceCells))
})
test('mixed nonlinear terms are rejected before a numerical owner is created',async()=>{
  const input=await task('=A1*B1'), context=createWasmTaskControl('solver','r','solver-book',0), fixture=binding(context)
  const result=await calculateSolver(fixture.loaded,input,context,new GoalSeekGate(),check,()=>{})
  assert.equal(result.output.state.status,'linearityUnproven');assert.equal(result.output.state.feasible,false)
  assert.equal(result.output.values.length,0);assert.equal(fixture.stats.matrix,null)
})
test('a branch beyond all old probe points cannot be reported as a certified optimum',async()=>{
  const input=await task('=IF(A1>100,100000,3*A1+2*B1+7)'), context=createWasmTaskControl('solver','r','solver-book',0), fixture=binding(context)
  const result=await calculateSolver(fixture.loaded,input,context,new GoalSeekGate(),check,()=>{})
  assert.equal(result.output.state.status,'linearityUnproven');assert.equal(result.output.state.evaluations,1)
  assert.equal(result.output.state.feasible,false);assert.equal(result.output.values.length,0);assert.equal(fixture.stats.matrix,null)
})
test('original constraint precision is not silently relaxed to the coefficient comparison tolerance',async()=>{
  for(const precision of [0,1e-12,1e-6]) {
    const input=await task(),context=createWasmTaskControl('solver','r','solver-book',0),fixture=binding(context)
    input.options.precision=precision;input.options.constraints[0].right=4-1e-10
    const result=await calculateSolver(fixture.loaded,input,context,new GoalSeekGate(),check,()=>{})
    assert.equal(result.output.state.status,precision<1e-10?'numericLimit':'optimal')
    assert.equal(result.output.values.length,precision<1e-10?0:2);assert.equal(fixture.stats.freed,1)
  }
})
test('invalid formula values and stop during coefficient generation do not return author writes',async()=>{
  for(const formula of ['=1/0','=3*A1+2*B1+7']){
    const input=await task(formula), context=createWasmTaskControl('solver','r','solver-book',0), fixture=binding(context), gate=new GoalSeekGate()
    if(formula!=='=1/0')gate.control('stop')
    const result=await calculateSolver(fixture.loaded,input,context,gate,check,()=>{})
    assert.equal(result.output.state.status,formula==='=1/0'?'invalidValue':'stopped');assert.equal(result.output.values.length,0);assert.equal(fixture.stats.matrix,null)
  }
})
test('queued solver controls belong to their request and stale handles cannot control a later task',async()=>{
  const sent=[], port={postMessage:message=>sent.push(message),terminate(){},onmessage:null,onerror:null}
  const client=new OfficeComputeClient({workerFactory:()=>port,wasmModuleUrl:'https://office.test/compute.js',initializationTimeoutMs:10000})
  try {
    const first=client.submit(await task(),{documentId:'solver-book',modelRevision:0,ownership:'copy'});void first.promise.catch(()=>{})
    assert.equal(first.controlSolver('pause'),true);assert.equal(first.controlGoalSeek('pause'),false)
    first.cancel();await assert.rejects(first.promise);assert.equal(first.controlSolver('resume'),false)
    const second=client.submit(await task(),{documentId:'solver-book',modelRevision:0,ownership:'copy'});void second.promise.catch(()=>{})
    assert.equal(first.controlSolver('stop'),false);assert.equal(second.controlSolver('stop'),true);assert.equal(second.controlSolver('resume'),false)
    second.cancel();await assert.rejects(second.promise)
  } finally {client.dispose()}
})
