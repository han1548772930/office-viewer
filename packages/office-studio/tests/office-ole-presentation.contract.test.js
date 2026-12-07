import assert from 'node:assert/strict'
import { test } from 'vitest'
import { officeOleHasPngPresentation, replaceOfficeOlePresentation } from '../src/features/attachments/office-ole-native.ts'

function carrier(count = 0, icon = false) {
  const source = { objectXml: `<oleObject dvAspect="${icon ? 'DVASPECT_ICON' : 'DVASPECT_CONTENT'}"/>`,
    package: { ownerPart: 'xl/worksheets/sheet1.xml', parts: [], relationships: [] }, packageFileIds: {} }
  for (let index = 0; index < count; index++) {
    const path = `xl/media/preview${index}.png`
    source.package.parts.push({ partName: path, contentType: 'image/png', dataBase64: 'AA==' })
    source.package.relationships.push({ id: `image${index}`, relationshipType: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', target: `../media/preview${index}.png`, external: false })
    source.packageFileIds[path] = `old-${index}`
  }
  return { kind: 'sheet', nativeSource: source }
}

test('OLE presentation scans can reach the end without referencing a foreign replacement set', () => {
  const empty = carrier()
  assert.equal(officeOleHasPngPresentation(empty), false)
  assert.deepEqual(replaceOfficeOlePresentation(empty, { sha256: 'new-preview' }), [])
  const object = carrier(2)
  assert.equal(officeOleHasPngPresentation(object), true)
  assert.deepEqual(replaceOfficeOlePresentation(object, { sha256: 'new-preview' }), ['old-0', 'old-1'])
  assert.deepEqual(Object.values(object.nativeSource.packageFileIds), ['new-preview', 'new-preview'])
  assert.ok(object.nativeSource.package.parts.every(part => !Object.hasOwn(part, 'dataBase64')))
})

test('OLE objects displayed as icons keep their icon resources unchanged', () => {
  const object = carrier(1, true), before = structuredClone(object)
  assert.equal(officeOleHasPngPresentation(object), false)
  assert.deepEqual(replaceOfficeOlePresentation(object, { sha256: 'new-preview' }), [])
  assert.deepEqual(object, before)
})
