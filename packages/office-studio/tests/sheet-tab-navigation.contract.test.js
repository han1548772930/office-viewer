import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sheetTabNavigationIndex, snapshotSheetTabOwner, sameSheetTabOwner } from '../src/features/sheet-workbench/sheet-tab-navigation.ts'

test('horizontal tab navigation clamps at both boundaries instead of wrapping to another sheet', () => {
  assert.equal(sheetTabNavigationIndex(3, 0, 'ArrowLeft'), 0)
  assert.equal(sheetTabNavigationIndex(3, 2, 'ArrowRight'), 2)
  assert.equal(sheetTabNavigationIndex(3, 1, 'ArrowLeft'), 0)
  assert.equal(sheetTabNavigationIndex(3, 1, 'ArrowRight'), 2)
  assert.equal(sheetTabNavigationIndex(1, 0, 'ArrowRight'), 0)
})

test('Enter and Space activate the focused tab and the accepted Home/End aliases retain end navigation', () => {
  for (const key of ['Enter', ' ']) assert.equal(sheetTabNavigationIndex(3, 1, key), 1)
  assert.equal(sheetTabNavigationIndex(3, 1, 'Home'), 0)
  assert.equal(sheetTabNavigationIndex(3, 1, 'End'), 2)
  assert.equal(sheetTabNavigationIndex(3, 1, 'Escape'), undefined)
})

test('removed tabs and invalid indices never produce an activation target', () => {
  for (const [count, at] of [[0, 0], [3, -1], [3, 3], [3, 1.5], [Infinity, 0]]) {
    assert.equal(sheetTabNavigationIndex(count, at, 'ArrowRight'), undefined)
  }
})

test('tab focus reentrancy checks preserve the original instance, unit, sheet and user values', () => {
  const instance = {}, owner = [instance, 'book', 'one', 'user'], captured = snapshotSheetTabOwner(owner)
  assert.notEqual(captured, owner)
  assert.equal(sameSheetTabOwner(captured, [instance, 'book', 'one', 'user']), true)
  for (const next of [[{}, 'book', 'one', 'user'], [instance, 'other', 'one', 'user'],
    [instance, 'book', 'two', 'user'], [instance, 'book', 'one', 'peer']]) assert.equal(sameSheetTabOwner(captured, next), false)
  owner[1] = 'replacement'
  assert.equal(sameSheetTabOwner(captured, owner), false)
})
