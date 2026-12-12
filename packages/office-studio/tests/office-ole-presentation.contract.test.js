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


test('native JPEG and PNG presentations refresh in place without changing relationship types', () => {
  const object = carrier(2), source = object.nativeSource
  const jpeg = source.package.parts[1]
  delete source.packageFileIds[jpeg.partName]
  jpeg.partName = 'xl/media/preview1.jpg'; jpeg.contentType = 'image/jpeg'
  source.packageFileIds[jpeg.partName] = 'old-1'
  source.package.relationships[1].target = '../media/preview1.jpg'
  const relationships = structuredClone(source.package.relationships)
  assert.deepEqual(replaceOfficeOlePresentation(object, { sha256: 'jpg', mimeType: 'image/jpeg' }), ['old-1'])
  assert.equal(source.package.parts[0].dataBase64, 'AA==')
  assert.equal(jpeg.dataBase64, undefined)
  assert.deepEqual(replaceOfficeOlePresentation(object, { sha256: 'png', mimeType: 'image/png' }), ['old-0'])
  assert.deepEqual(source.package.relationships, relationships)
  assert.equal(source.packageFileIds[jpeg.partName], 'jpg')
})
