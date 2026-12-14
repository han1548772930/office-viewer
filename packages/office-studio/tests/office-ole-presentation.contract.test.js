import { validOleRaster } from '../src/features/attachments/office-ole-preview-contract.ts'
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createHash } from 'node:crypto'
import { officeOleDisplayMatches, officeOlePresentationTypes, officeOleHasPngPresentation, replaceOfficeOlePresentation } from '../src/features/attachments/office-ole-native.ts'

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


for (const ext of ['webp', 'bmp', 'gif', 'emf', 'wmf']) test(`${ext} content only refreshes on a matching encoder result and a local image relationship`, () => {
  for (const icon of [false, true]) {
    const object = carrier(3, icon), source = object.nativeSource
    for (const index of [1, 2]) {
      const part = source.package.parts[index], relationship = source.package.relationships[index]
      delete source.packageFileIds[part.partName]
      part.contentType = `image/${ext}`; part.partName = `xl/media/preview${index}.${ext}`
      source.packageFileIds[part.partName] = `old-${index}`
      relationship.target = `../media/preview${index}.${ext}`; relationship.external = index === 2
    }
    assert.deepEqual(officeOlePresentationTypes(object), icon ? [] : ['image/png', `image/${ext}`])
    const original = structuredClone(source.package.relationships)
    replaceOfficeOlePresentation(object, { sha256: 'fallback', mimeType: 'image/png' })
    assert.equal(source.packageFileIds[`xl/media/preview1.${ext}`], 'old-1')
    assert.deepEqual(replaceOfficeOlePresentation(object, { sha256: ext, mimeType: `image/${ext}` }), icon ? [] : ['old-1'])
    assert.equal(source.packageFileIds[`xl/media/preview1.${ext}`], icon ? 'old-1' : ext)
    assert.equal(source.packageFileIds[`xl/media/preview2.${ext}`], 'old-2')
    assert.deepEqual(source.package.relationships, original)
  }
})

test('encoded previews require bounded dimensions, a complete BMP stride and one complete GIF frame', () => {
  const bmp = Uint8Array.from(Buffer.from('Qk06AAAAAAAAADYAAAAoAAAAAQAAAAEAAAABABgAAAAAAAQAAAAAAAAAAAAAAAAAAAAAAAAAAAD/AA==', 'base64'))
  const gif = Uint8Array.from(Buffer.from('R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==', 'base64'))
  assert.equal(validOleRaster(bmp, 'image/bmp'), true)
  assert.equal(validOleRaster(gif, 'image/gif'), true)
  assert.equal(validOleRaster(bmp, 'image/bmp', { width: 2, height: 3 }), false)
  assert.equal(validOleRaster(gif, 'image/gif', { width: 2, height: 3 }), false)
  for (const [at, value] of [[18, 0], [22, 2], [30, 1], [10, 0]]) {
    const invalid = bmp.slice(); invalid[at] = value
    assert.equal(validOleRaster(invalid, 'image/bmp'), false)
  }
  for (const [at, value] of [[6, 0], [19, 0], [24, 2], [30, 255], [32, 1]]) {
    const invalid = gif.slice(); invalid[at] = value
    assert.equal(validOleRaster(invalid, 'image/gif'), false)
  }
})


test('only a matching native part and its unchanged browser projection can refresh', () => {
  const object = carrier(1), files = { old: { mimeType: 'image/emf', dataBase64: 'AA==' } }
  const hash = createHash('sha256').update(Buffer.from('AQ==', 'base64')).digest('hex')
  object.nativeSource.previewProjection = { original: 'old', display: hash }
  assert.equal(officeOleDisplayMatches(object, 'data:image/bmp;base64,AQ==', ['old'], files), true)
  assert.equal(officeOleDisplayMatches(object, 'data:image/png;base64,AQ==', ['other'], files), false)
  assert.equal(officeOleDisplayMatches(object, 'data:image/bmp;base64,Ag==', ['old'], files), false)
  assert.equal(officeOleDisplayMatches(object, 'data:image/emf;base64,AA==', ['old'], files), true)
})

test('VML-only preview binds the generated SVG to its native image and preserves unrelated pictures', () => {
  const object = carrier(), source = object.nativeSource, legacy = carrier(1).nativeSource
  source.legacyPackage = { ...legacy.package, ownerPart: 'xl/drawings/vmlDrawing1.vml' }
  source.legacyPackageFileIds = legacy.packageFileIds
  const svg = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg"><text>A &amp; B</text></svg>')
  source.previewProjection = { original: 'old-0', display: createHash('sha256').update(svg).digest('hex') }
  const displayed = `data:image/svg+xml;base64,${svg.toString('base64')}`
  assert.deepEqual(officeOlePresentationTypes(object), ['image/png'])
  const replaced = replaceOfficeOlePresentation(object, { sha256: 'new', mimeType: 'image/png' })
  assert.deepEqual(replaced, ['old-0'])
  assert.equal(officeOleDisplayMatches(object, displayed, replaced, {}), true)
  assert.equal(officeOleDisplayMatches(object, displayed, ['unrelated'], {}), false)
  assert.equal(officeOleDisplayMatches(object, 'data:image/svg+xml;base64,QQ==', replaced, {}), false)
  assert.equal(source.legacyPackageFileIds['xl/media/preview0.png'], 'new')
})
