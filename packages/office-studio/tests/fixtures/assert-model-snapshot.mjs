import assert from 'node:assert/strict'

/** Persisted model snapshots omit optional properties whose value is undefined. */
export function assertModelSnapshot(actual, expected, message) {
  const snapshot = value => JSON.parse(JSON.stringify(value))
  assert.deepEqual(snapshot(actual), snapshot(expected), message)
}

/** Undo restores document content; the live unsaved indicator follows the savepoint. */
export function assertWorkbookContent(actual, expected, message) {
  const content = value => { const copy = JSON.parse(JSON.stringify(value)); delete copy.modified; return copy }
  assert.deepEqual(content(actual), content(expected), message)
}
