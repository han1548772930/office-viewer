import assert from 'node:assert/strict'
import { test } from 'vitest'
import { bindImportedWorkbookRevisions } from '../src/parser/workbook-revisions-source.ts'

test('native revision bindings use model sheet identity, independent of tab order', () => {
  const source = {
    version: 1,
    sheets: [
      { sheetKey: 'First', nativeId: 37 },
      { sheetKey: 'Other', nativeId: 4 },
    ],
    logs: [{ relationshipId: 'session', xml: '<revisions/>' }],
  }
  const first = { id: 'model-a', name: 'First' }
  const other = { id: 'model-b', name: 'Other' }
  const bound = bindImportedWorkbookRevisions(source, [other, first])
  first.name = 'Renamed'

  assert.deepEqual(bound.sheets, [
    { sheetKey: 'model-a', nativeId: 37 },
    { sheetKey: 'model-b', nativeId: 4 },
  ])
  assert.deepEqual(bound.logs, source.logs)
  assert.equal(source.sheets[0].sheetKey, 'First')
})
