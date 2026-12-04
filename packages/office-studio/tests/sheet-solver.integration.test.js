import assert from 'node:assert/strict'
import { beforeAll, afterAll, test } from 'vitest'
import { createServer } from 'vite'
import { nodeComputeWorkerOptions } from './fixtures/node-compute-worker.js'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { sheetSolverCommandInput } from '../src/api/sheet-solver-commands.ts'
import { solverFormOptions, solverOptionsForm } from '../src/features/sheet-workbench/sheet-solver-form.ts'
import { readSheetSolverSettings, writeSheetSolverSettings } from '../src/features/sheet-workbench/sheet-solver-persistence.ts'

// Drafts only: requires regenerated production compute WASM. No JS LP substitute.
let vite, sdk, Client, FormulaService, workerOptions
beforeAll(async () => {
  workerOptions = await nodeComputeWorkerOptions()
  vite = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  sdk = await vite.ssrLoadModule('/packages/office-studio/src/index.ts')
  ;({ OfficeComputeClient: Client } = await vite.ssrLoadModule('/packages/office-studio/src/compute/client.ts'))
  ;({ FormulaRecalculationService: FormulaService } = await vite.ssrLoadModule('/packages/office-studio/src/features/formula/formula-recalculation-service.ts'))
}, 60_000)
afterAll(async () => { await vite?.close() })
function model() {
  const book = createBlankWorkbook(); book.calculationMode = 'manual'
  const sheet = book.sheets[0]
  sheet.cells = { '0:0': createCell(0,0,1), '0:1': createCell(0,1,1), '0:2': { ...createCell(0,2,2), formula: '=A1+B1' },
    '0:3': { ...createCell(0,3,13), formula: '=E1+1' }, '0:4': { ...createCell(0,4,12), formula: '=3*A1+2*B1+7' } }
  return book
}
function settings(book) {
  const sheetId = book.sheets[0].id, address = column => ({ sheetId, row:0, column })
  return { objective: address(4), changingCells:[address(0),address(1)], optimize:'max', targetValue:0,
    constraints:[{left:address(2),relation:'<=',right:4},{left:address(0),relation:'<=',right:2},{left:address(1),relation:'<=',right:3}],
    nonNegative:true,precision:1e-6,automaticScaling:false,maxIterations:1000,maxTimeSeconds:120 }
}
function open(t, book = model()) {
  const client = new Client(workerOptions), studio = new sdk.OfficeStudio({ workbook:book, computeClient:client, formulaServiceFactory:()=>new FormulaService(workerOptions) })
  const api = sdk.FOffice.newAPI(studio), workbook = api.getActiveWorkbook(), sheet = workbook.getActiveSheet()
  t.onTestFinished(()=>{ studio.dispose(); client.dispose() })
  return {book,studio,api,workbook,sheet}
}
test('production Solver finds the optimum, recalculates manual dependents and saves one reversible edit', async t => {
  const {book,studio,api,workbook,sheet}=open(t), {objective,...input}=settings(book)
  const result=await sheet.getRange('E1').solve(input)
  assert.equal(result.state.status,'optimal'); assert.equal(result.accepted,true)
  assert.equal(sheet.getRange('A1').getValue(),2); assert.equal(sheet.getRange('B1').getValue(),2)
  assert.equal(sheet.getRange('E1').getValue(),17); assert.equal(sheet.getRange('D1').getValue(),18)
  assert.equal(studio.editor.history.units[book.id].undo.length,1)
  workbook.undo(); assert.equal(sheet.getRange('A1').getValue(),1); assert.equal(sheet.getRange('D1').getValue(),13)
  workbook.redo(); assert.equal(sheet.getRange('D1').getValue(),18)
  const saved=workbook.save(), reopened=api.createWorkbook({...saved,id:'solver-reopened'})
  assert.equal(reopened.getActiveSheet().getRange('E1').getValue(),17)
  const restored = readSheetSolverSettings(studio.getWorkbookModel('solver-reopened'),book.sheets[0].id)
  assert.deepEqual(restored,settings(book))
},60_000)
test('decline, invalid model, nonlinear model and cancellation leave authors untouched',async t=>{
  const {book,studio,sheet}=open(t), {objective,...input}=settings(book)
  const result=await sheet.getRange('E1').solve(input,{accept:()=>false}); assert.equal(result.accepted,false)
  const controller=new AbortController()
  await assert.rejects(sheet.getRange('E1').solve(input,{signal:controller.signal,onProgress:()=>controller.abort()}))
  assert.equal(sheet.getRange('A1').getValue(),1); assert.equal(studio.editor.history.units[book.id].undo.length,0)
  const nonlinear=model(); nonlinear.sheets[0].cells['0:4'].formula='=A1*B1'
  const other=open(t,nonlinear), {objective:_,...otherInput}=settings(nonlinear)
  const rejected=await other.sheet.getRange('E1').solve(otherInput)
  assert.equal(rejected.state.status,'linearityUnproven'); assert.equal(rejected.accepted,false)
  assert.equal(other.studio.editor.history.units[nonlinear.id].undo.length,0)
},60_000)
test('infeasible and unbounded models return distinct terminal results without applying a default candidate',async t=>{
  const {book,sheet}=open(t), {objective,...input}=settings(book)
  const infeasible=await sheet.getRange('E1').solve({...input,constraints:[...input.constraints,{left:input.changingCells[0],relation:'>=',right:3}]})
  assert.equal(infeasible.state.status,'infeasible'); assert.equal(infeasible.accepted,false)
  const unbounded=await sheet.getRange('E1').solve({...input,constraints:[]})
  assert.equal(unbounded.state.status,'unbounded'); assert.equal(unbounded.accepted,false)
  assert.equal(sheet.getRange('A1').getValue(),1)
},60_000)
test('specified objective and unrestricted negative minimum use the same production formula path',async t=>{
  const {book,sheet}=open(t), {objective,...input}=settings(book)
  const target=await sheet.getRange('E1').solve({...input,optimize:'value',targetValue:13})
  assert.equal(target.accepted,true);assert.ok(Math.abs(sheet.getRange('E1').getValue()-13)<1e-6)
  const negative=model(), address={sheetId:negative.sheets[0].id,row:0,column:0}
  negative.sheets[0].cells['0:4'].formula='=A1'
  const other=open(t,negative), {objective:_,...minimum}=settings(negative)
  const result=await other.sheet.getRange('E1').solve({...minimum,optimize:'min',nonNegative:false,changingCells:[address],
    constraints:[{left:address,relation:'>=',right:-5},{left:address,relation:'<=',right:-2}]})
  assert.equal(result.accepted,true);assert.ok(Math.abs(other.sheet.getRange('A1').getValue()+5)<1e-6)
},60_000)
test('continue resumes a limited real tableau and stale acceptance cannot overwrite a later edit',async t=>{
  const {book,studio,sheet}=open(t), {objective,...input}=settings(book)
  let control, limits=0
  const result=await sheet.getRange('E1').solve({...input,maxIterations:1},{onControl:handler=>{control=handler},onProgress:progress=>{
    if(progress.status==='iterationLimit'&&progress.paused){limits++;control('resume')}
  },accept:()=>false})
  assert.equal(result.state.status,'optimal'); assert.ok(limits>0)
  await assert.rejects(sheet.getRange('E1').solve(input,{accept:()=>{sheet.getRange('A2').setValue(99);return true}}))
  assert.equal(sheet.getRange('A1').getValue(),1);assert.equal(sheet.getRange('A2').getValue(),99)
  assert.equal(studio.editor.history.units[book.id].undo.length,1)
},60_000)
test('constraint references and changing cells require read/edit access before compute submission',async t=>{
  const book=model(), target=book.sheets[0]
  target.rangeProtectionRules=[{id:'private',permissionId:'private',ownerUserId:'remote',allowedUserIds:[],editState:'onlyMe',
    viewState:'noOneElseCanView',ranges:[{startRow:0,endRow:0,startCol:2,endCol:2}]}]
  const client=new Client(workerOptions);let submissions=0;client.submit=()=>{submissions++;throw new Error('must reject first')}
  const studio=new sdk.OfficeStudio({workbook:book,computeClient:client}), api=sdk.FOffice.newAPI(studio)
  t.onTestFinished(()=>{studio.dispose();client.dispose()})
  const {objective,...input}=settings(book)
  await assert.rejects(api.getActiveWorkbook().getActiveSheet().getRange('E1').solve(input));assert.equal(submissions,0)
})
test('range expansion preserves quoted sheet names, pairs constraints and rejects accessors without invoking them',()=>{
  const book=model();book.sheets[0].name="Plan; O'Brien"
  const original=settings(book), form=solverOptionsForm(book,original)
  form.changingReference="'Plan; O''Brien'!A1:B1"
  assert.deepEqual(solverFormOptions(book,book.sheets[0].id,form),original)
  assert.throws(()=>solverFormOptions(book,book.sheets[0].id,{...form,constraints:[{left:'A1:B1',relation:'<=',right:'C1'}]}))
  assert.throws(()=>solverFormOptions(book,book.sheets[0].id,{...form,changingReference:'A1:A201'}))
  let reads=0
  assert.throws(()=>sheetSolverCommandInput({...original,unitId:book.id,get precision(){reads++;return 1e-6}}));assert.equal(reads,0)
  assert.throws(()=>sheetSolverCommandInput({...original,unitId:book.id,constraints:[{...original.constraints[0],get right(){reads++;return 4}}]}));assert.equal(reads,0)
})
test('native Solver names retain scope, unknown extensions and unrelated names without a second settings authority',()=>{
  const book=model(), sheet=book.sheets[0], options=settings(book)
  sheet.metadata={localDefinedNames:[{name:'AuthorName',refersTo:'42'},{name:'solver_ext',refersTo:'123',hidden:true}]}
  writeSheetSolverSettings(book,options);assert.deepEqual(readSheetSolverSettings(book,sheet.id),options)
  const names=sheet.metadata.localDefinedNames
  assert.equal(names.find(name=>name.name==='solver_adj').refersTo,`'${sheet.name}'!$A$1,'${sheet.name}'!$B$1`)
  assert.equal(names.find(name=>name.name==='solver_ext').refersTo,'123')
  writeSheetSolverSettings(book,{...options,constraints:[]})
  assert.equal(sheet.metadata.localDefinedNames.some(name=>name.name==='solver_lhs1'),false)
  assert.equal(sheet.metadata.localDefinedNames.find(name=>name.name==='AuthorName').refersTo,'42')
  sheet.metadata.localDefinedNames.find(name=>name.name==='solver_eng').refersTo='1'
  assert.throws(()=>readSheetSolverSettings(book,sheet.id),/Simplex/)
  assert.equal(sheet.metadata.localDefinedNames.find(name=>name.name==='solver_eng').refersTo,'1')
})
test('parameter-only command and restore decision preserve input values and retain reversible native settings',async t=>{
  const {book,studio,workbook,sheet}=open(t),{objective,...input}=settings(book)
  sheet.getRange('E1').setSolverSettings(input)
  assert.deepEqual(sheet.getRange('E1').getSolverSettings(),settings(book))
  assert.equal(sheet.getRange('A1').getValue(),1);assert.equal(studio.editor.history.units[book.id].undo.length,1)
  workbook.undo();assert.equal(sheet.getRange('E1').getSolverSettings(),undefined)
  const result=await sheet.getRange('E1').solve(input,{accept:()=>false,saveSettingsOnDecline:true})
  assert.equal(result.accepted,false);assert.equal(result.changed,true)
  assert.equal(sheet.getRange('A1').getValue(),1);assert.deepEqual(sheet.getRange('E1').getSolverSettings(),settings(book))
  sheet.getRange('E1').resetSolverSettings();assert.equal(sheet.getRange('E1').getSolverSettings(),undefined)
  workbook.undo();assert.deepEqual(sheet.getRange('E1').getSolverSettings(),settings(book))
},60_000)
