import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankSheet } from '../src/domain/model.ts'
import { createSheetDataValidationRule } from '../src/features/sheet-validation/validation-engine.ts'
import { inspectSheetValidationSelection, matchingSheetValidationRules, sheetValidationSelectionDraft } from '../src/features/sheet-validation/validation-selection.ts'
import { planSheetDataValidationCommand } from '../src/features/sheet-validation/validation-rule-command.ts'
import { sheetValidationFormulaAt } from '../src/features/sheet-validation/validation-formulas.ts'

const range=(startRow,endRow=startRow,column=0)=>({startRow,endRow,startCol:column,endCol:column})
const rule=(id,ranges,extra={})=>createSheetDataValidationRule({id,type:'whole',operator:'between',formula1:'1',formula2:'10',...extra},ranges)
test('empty, uniform, partial and mixed selections are distinct without materializing a whole column',()=>{
  const rules=[rule('first',[range(0,9)]),rule('second',[range(10,19)])],before=structuredClone(rules)
  assert.equal(inspectSheetValidationSelection(rules,[range(20)]).kind,'empty')
  assert.equal(inspectSheetValidationSelection(rules,[range(0,19)]).kind,'uniform')
  assert.equal(inspectSheetValidationSelection(rules,[range(0,1_048_575)]).kind,'partial')
  rules[1].formula2='20';assert.equal(inspectSheetValidationSelection(rules,[range(0,19)]).kind,'mixed')
  rules[1].formula2='10';assert.deepEqual(rules,before)
  assert.throws(()=>inspectSheetValidationSelection(rules,[]))
})
test('extend keeps relative predicates at each destination; cancel or new settings never changes the source',()=>{
  const original=rule('relative',[range(5,8)],{type:'custom',operator:undefined,formula1:'=B6>0',formula2:undefined})
  const before=structuredClone(original),selection=inspectSheetValidationSelection([original],[range(3,10)])
  assert.equal(selection.kind,'partial');assert.equal(sheetValidationSelectionDraft(selection,false),undefined)
  const draft=sheetValidationSelectionDraft(selection,true)
  assert.equal(draft.id,original.id);assert.equal(draft.formula1,'=B4>0')
  assert.equal(sheetValidationFormulaAt(draft.formula1,draft,8,0),'=B9>0');assert.deepEqual(original,before)
})
test('matching uses relative formula semantics and retains different extension provenance and messages',()=>{
  const first=rule('one',[range(0)],{type:'custom',operator:undefined,formula1:'=B1>0',formula2:undefined})
  const second=rule('two',[range(8)],{...first,id:'two',operator:undefined,formula1:'=B9>0',formula2:undefined})
  const third={...second,id:'three',prompt:'Different'},fourth={...second,id:'four',metadata:{native:'keep'}}
  assert.deepEqual(matchingSheetValidationRules([first,second,third,fourth],first).map(rule=>rule.id),['one','two'])
})
test('one matching plan expands all target ranges and preserves unrelated rule coverage',()=>{
  const sheet=createBlankSheet('Plan');sheet.dataValidations=[rule('one',[range(0,2)]),rule('two',[range(8,9)]),rule('other',[range(20)],{formula2:'100'})]
  const before=structuredClone(sheet.dataValidations)
  const plan=planSheetDataValidationCommand(sheet,{action:'replace',rule:{...before[0],formula2:'50'},applyToMatchingRuleId:'one'})
  assert.equal(plan.changed,true);assert.deepEqual(sheet.dataValidations,before)
  assert.deepEqual(plan.rules.at(-1).ranges,[range(0,2),range(8,9)])
  assert.equal(plan.rules.at(-1).formula2,'50');assert.deepEqual(plan.rules[0],before[2])
  assert.ok(plan.ranges.some(area=>area.startRow===8))
  assert.throws(()=>planSheetDataValidationCommand(sheet,{action:'set',rule:before[0],applyToMatchingRuleId:'missing'}))
})
test('new Office prompt and error lengths are bounded while unchanged imported text is preserved',()=>{
  assert.throws(()=>rule('new',[range(0)],{promptTitle:'x'.repeat(33)}))
  assert.throws(()=>rule('new',[range(0)],{error:'x'.repeat(256)}))
  const imported={...rule('imported',[range(0)]),prompt:'x'.repeat(300)}
  const edited=createSheetDataValidationRule({...imported,showInputMessage:true},imported.ranges,imported)
  assert.equal(edited.prompt,imported.prompt)
})

test('fixed rule operand formulas at different anchors are not merged as the same setting',()=>{
  const first=rule('a',[range(0)],{type:'checkbox',operator:undefined,formula1:'=ROW()',formula2:'0'})
  const second={...first,id:'b',ranges:[range(8)]}
  assert.deepEqual(matchingSheetValidationRules([first,second],first).map(rule=>rule.id),['a'])
  const sheet=createBlankSheet('Identity');sheet.dataValidations=[first,second]
  assert.throws(()=>planSheetDataValidationCommand(sheet,{action:'set',rule:{...first,id:'other'},applyToMatchingRuleId:'a'}))
})
