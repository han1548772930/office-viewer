import assert from 'node:assert/strict'
import { test } from 'vitest'
import { documentContextItems } from '../src/components/document/document-context-menu-state.ts'

test('nested context overrides can restrict but cannot grant permission or expose a hidden descendant', () => {
  const child = { id: 'item', type: 'button', title: 'List', commandId: 'apply', disabled: true }
  const parent = { id: 'group', title: 'Paragraph', children: [child] }
  const configured = documentContextItems([parent], (_id, command) => command === 'apply' ? { title: 'Apply list', disabled: false } : undefined)
  assert.equal(configured[0].children[0].disabled, true)
  assert.equal(configured[0].children[0].title, 'Apply list')
  assert.equal(child.title, 'List')
  assert.deepEqual(documentContextItems([parent], id => id === 'item' ? { hidden: true } : undefined), [])
  assert.equal(documentContextItems([{ ...parent, disabled: true, children: [{ ...child, disabled: false }] }], () => undefined)[0].children[0].disabled, true)
})
