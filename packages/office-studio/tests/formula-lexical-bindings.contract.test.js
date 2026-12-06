import { test } from 'vitest'
import assert from 'node:assert/strict'
import { mapFormulaIdentifiers, visitFormulaIdentifiers } from '../src/features/formula/formula-identifiers.ts'
import { renameFormulaTableReferences } from '../src/features/formula/formula-table-rename.ts'

const qualify = formula => mapFormulaIdentifiers(formula, token => token.kind === 'name'
  ? { name: token.name, sheetName: '[1]Source' } : undefined)

test('LET bindings start after their value and stop at the owning call', () => {
  assert.equal(qualify('=LET(amount,amount+1,next,amount+tax,next)+amount'),
    "=LET(amount,'[1]Source'!amount+1,next,amount+'[1]Source'!tax,next)+'[1]Source'!amount")
  assert.equal(qualify('=LET(amount,1,LET(amount,amount+1,amount)+amount)+amount'),
    "=LET(amount,1,LET(amount,amount+1,amount)+amount)+'[1]Source'!amount")
})

test('LAMBDA parameters, nested arrays, escaped strings and explicit names retain their scope', () => {
  assert.equal(qualify('=LAMBDA(amount,LET(next,{1,2;3,4},amount+tax))(amount)'),
    "=LAMBDA(amount,LET(next,{1,2;3,4},amount+'[1]Source'!tax))('[1]Source'!amount)")
  assert.equal(qualify('=LET(amount,"a,())""b",amount&"amount")'), '=LET(amount,"a,())""b",amount&"amount")')
  assert.equal(qualify("=LET(amount,1,'Local'!amount+amount)"), "=LET(amount,1,'[1]Source'!amount+amount)")
  assert.equal(qualify('=_xlfn.LET(amount;1;amount+tax)'), "=_xlfn.LET(amount;1;amount+'[1]Source'!tax)")
})

test('table rename distinguishes scoped bare names from structured table operands', () => {
  assert.equal(renameFormulaTableReferences('=LET(Sales,Sales,Sales)+Sales[Value]+Sales', 'Sales', 'Revenue'),
    '=LET(Sales,Revenue,Sales)+Revenue[Value]+Revenue')
  assert.equal(renameFormulaTableReferences('=LAMBDA(Sales,Sales)(Sales)', 'Sales', 'Revenue'), '=LAMBDA(Sales,Sales)(Revenue)')
})

test('bound function values are not reported as workbook functions or names', () => {
  const names = []
  visitFormulaIdentifiers('=LET(fn,LAMBDA(value,value+tax),fn(amount))+fn(amount)', token => names.push(token.name))
  assert.deepEqual(names, ['LET', 'LAMBDA', 'tax', 'amount', 'fn', 'amount'])
})

test('bare external names remain foreign even when a local definition or LET parameter uses the same name', () => {
  const formula = '=LET(amount,1,[2]amount+amount)+[3]fn(amount)', identifiers = []
  visitFormulaIdentifiers(formula, token => identifiers.push(token))
  assert.deepEqual(identifiers.filter(token => token.external).map(token => [token.name, token.sheetName]), [['amount', '[2]'], ['fn', '[3]']])
  assert.equal(mapFormulaIdentifiers(formula, token => token.external || token.kind === 'function' ? undefined : { name: token.name, sheetName: 'Local' }),
    "=LET(amount,1,[2]amount+amount)+[3]fn('Local'!amount)")
})
