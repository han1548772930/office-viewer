import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { OFFICE_OLE_MAX_BYTES, officeOleBase64Size, officeOleDirectoryEntryBytes, normalizeOfficeOleFile } from '../src/domain/office-ole-attachment.ts'
import { hydrateNativeOfficeOleAttachments, readOfficeOleResource } from '../src/features/attachments/office-ole-resource.ts'
import { prepareOfficeOleModel } from '../src/features/attachments/office-ole-io.ts'
import { accountOfficeOleNativePackages, officeOleRetainedFile, officeOleRetainedPart } from '../src/features/attachments/office-ole-native.ts'
import { decodeDocumentBody, encodeDocumentBody } from '../src/api/document-body-codec.ts'
import { documentImageAtom, setDocumentImageAtom } from '../src/features/document/images/document-image-atom.ts'

const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const objectXml = `<w:object xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${relationships}" xmlns:o="urn:schemas-microsoft-com:office:office">
  <o:OLEObject Type="Embed" r:id="rId4"/></w:object>`

function nativeObject() {
  const model = createBlankDocument(), block = createParagraph('\uFFFC')
  const source = { version: 1, program: 'Package', objectXml,
    package: { version: 1, ownerPart: 'word/document.xml', relationships: [{ id: 'rId4',
      kind: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject',
      target: 'embeddings/a.bin', external: false }],
    parts: [{ partName: 'word/embeddings/a.bin', contentType: 'application/octet-stream', dataBase64: 'AA==' }] } }
  block.runs[0].metadata = { officeNativeEmbeddedSource: source }
  model.blocks = [block]
  return { model, source }
}

test('native-only document retains its byte-bearing dependency closure through export preparation', async () => {
  const { model, source } = nativeObject()
  source.nativePackageOnly = true
  const expected = structuredClone(source.package)
  hydrateNativeOfficeOleAttachments(model)
  assert.equal(model.diagnostics.at(-1).code, 'OFFICE_NATIVE_ATTACHMENT_RETAINED')
  assert.deepEqual(Object.keys(readOfficeOleResource(model).files), [])
  assert.equal(model.blocks[0].runs[0].metadata.officeOleAttachment.fileName, 'a.bin')
  assert.equal(officeOleRetainedFile(source).dataBase64, 'AA==')
  const output = await prepareOfficeOleModel(model, 'json')
  assert.deepEqual(output.blocks[0].runs[0].metadata.officeNativeEmbeddedSource.package, expected)
  assert.equal(source.packageFileIds, undefined)
})

test('retained raw OLE uses object relationship identity and refuses ambiguous or external packages', () => {
  const { source } = nativeObject()
  source.nativePackageOnly = true
  source.package.relationships.unshift({ ...source.package.relationships[0], id: 'image', kind: relationships + '/image',
    target: 'media/image.png' })
  source.package.parts.unshift({ partName: 'word/media/image.png', contentType: 'image/png', dataBase64: 'AAE=' })
  assert.equal(officeOleRetainedPart(source).name, 'a.bin')
  source.package.relationships[1].external = true
  assert.equal(officeOleRetainedPart(source), undefined)
  source.package.relationships[1].external = false
  source.package.parts.push({ ...source.package.parts[1], partName: '/word/embeddings/A.bin' })
  assert.equal(officeOleRetainedPart(source), undefined)
  source.package.parts.pop()
  source.objectXml = objectXml.replace('rId4', 'image')
  assert.equal(officeOleRetainedPart(source), undefined)
})

test('native closures charge all active occurrences and reject missing dependency parts before writing', async () => {
  const { model, source } = nativeObject()
  source.nativePackageOnly = true
  const budget = { objects: 1023, bytes: 64 * 1024 * 1024 - 1 }
  accountOfficeOleNativePackages(model, budget)
  assert.equal(budget.objects, 1024)
  assert.equal(budget.bytes, 64 * 1024 * 1024)
  assert.throws(() => accountOfficeOleNativePackages(model, budget), { code: 'OLE_RESOURCE_LIMIT' })
  assert.throws(() => accountOfficeOleNativePackages(model, { objects: 0, bytes: budget.bytes }), { code: 'OLE_RESOURCE_LIMIT' })
  source.package.parts[0].relationships = [{ id: 'missing', kind: relationships + '/image', target: 'preview.png', external: false }]
  await assert.rejects(prepareOfficeOleModel(model, 'native'), { code: 'OLE_MISSING_BYTES' })
  source.package.parts[0].relationships[0].external = true
  await prepareOfficeOleModel(model, 'native')
  source.package.parts.push({ ...source.package.parts[0] })
  await assert.rejects(prepareOfficeOleModel(model, 'native'), { code: 'OLE_INVALID_SOURCE' })
})

test('native part identity includes its name and content type after metadata changes', () => {
  const { source } = nativeObject()
  source.nativePackageOnly = true
  assert.equal(officeOleRetainedFile(source).name, 'a.bin')
  source.package.parts[0].partName = 'word/embeddings/book.docx'
  source.package.parts[0].contentType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  source.package.relationships[0].target = 'embeddings/book.docx'
  const changed = officeOleRetainedFile(source)
  assert.equal(changed.name, 'book.docx')
  assert.equal(changed.mimeType, source.package.parts[0].contentType)
})

test('worksheet retains its raw native package separately from the presentation', () => {
  const { source } = nativeObject()
  source.nativePackageOnly = true
  source.objectXml = `<oleObject xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${relationships}" r:id="rId4"/>`
  source.package.ownerPart = 'xl/worksheets/sheet1.xml'
  source.package.relationships[0].target = '../embeddings/book.xlsx'
  source.package.relationships[0].kind = relationships + '/package'
  source.package.parts[0].partName = 'xl/embeddings/book.xlsx'
  source.package.parts[0].contentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  assert.equal(officeOleRetainedFile(source).name, 'book.xlsx')
  source.objectXml = source.objectXml.replace('r:id=', 'link="linked" r:id=')
  assert.equal(officeOleRetainedPart(source), undefined)
})

test('aggregate quota declines the whole occurrence without creating a dangling file reference', () => {
  const { model, source } = nativeObject(), id = 'f'.repeat(64)
  const file = { name: 'existing', mimeType: 'application/octet-stream', size: OFFICE_OLE_MAX_BYTES, sha256: id,
    attachment: { mediaId: 'media', unitId: 'unit', sha256: id, size: OFFICE_OLE_MAX_BYTES } }
  model.metadata = { ...model.metadata, officeOleAttachments: { version: 1, files: { [id]: file } } }
  hydrateNativeOfficeOleAttachments(model)
  assert.equal(source.nativePackageOnly, true)
  assert.deepEqual(Object.keys(readOfficeOleResource(model).files), [id])
  assert.equal(source.package.parts[0].dataBase64, 'AA==')
  assert.equal(source.packageFileIds, undefined)
})

test('valid portable bytes leave the model once and return to their original part for native output', async () => {
  const { model, source } = nativeObject()
  hydrateNativeOfficeOleAttachments(model)
  assert.equal(Object.keys(readOfficeOleResource(model).files).length, 1)
  assert.equal(source.package.parts[0].dataBase64, undefined)
  const output = await prepareOfficeOleModel(model, 'json')
  assert.equal(output.blocks[0].runs[0].metadata.officeNativeEmbeddedSource.package.parts[0].dataBase64, 'AA==')
  assert.equal(source.package.parts[0].dataBase64, undefined)
  const writer = await prepareOfficeOleModel(model, 'native')
  assert.equal(writer.metadata.officeOleAttachments, undefined)
  assert.equal(writer.blocks[0].runs[0].metadata.officeNativeEmbeddedSource.package.parts[0].dataBase64, 'AA==')
  assert.equal(Object.keys(readOfficeOleResource(model).files).length, 1)
  assert.equal(Object.keys(readOfficeOleResource(output).files).length, 1)
})

test('stable native part extension keeps a renamed occurrence but never mislabels a wrapped file', () => {
  for (const [fileName, expected] of [['renamed.bin', 'renamed.bin'], ['inner.docx', 'a.bin']]) {
    const { model, source } = nativeObject()
    source.nativePackageOnly = true
    model.blocks[0].runs[0].metadata.officeOleAttachment = { version: 1, status: 'ready', fileName, attachmentId: 'f'.repeat(64) }
    hydrateNativeOfficeOleAttachments(model)
    const occurrence = model.blocks[0].runs[0].metadata.officeOleAttachment
    assert.equal(occurrence.fileName, expected)
    assert.equal(occurrence.attachmentId, undefined)
    assert.equal(occurrence.status, 'opaque')
  }
})

test('document body reopens the original OLE preview and its retained binary without a portable attachment entry', () => {
  const { model, source } = nativeObject()
  source.nativePackageOnly = true
  const run = model.blocks[0].runs[0]
  const src = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='
  setDocumentImageAtom(run, 'retained', { src, width: 160, height: 120, alt: 'file' })
  hydrateNativeOfficeOleAttachments(model)
  const encoded = encodeDocumentBody({ blocks: model.blocks, runs: [], paragraphs: [], metadata: {} })
  const decoded = decodeDocumentBody(encoded.body, encoded)
  const restored = decoded.content.blocks[0].runs[0]
  assert.equal(documentImageAtom(restored).image.src, src)
  assert.equal(restored.metadata.officeOleAttachment.fileName, 'a.bin')
  assert.equal(officeOleRetainedFile(restored.metadata.officeNativeEmbeddedSource).dataBase64, 'AA==')
})

test('attachment accounting includes UTF-8 filenames and rejects incorrect padding or decoded length', () => {
  const file = { name: '附件.bin', mimeType: 'application/octet-stream', size: 1, sha256: 'a'.repeat(64), dataBase64: 'AA==' }
  assert.equal(officeOleDirectoryEntryBytes(file.sha256, file), new TextEncoder().encode(JSON.stringify([file.sha256, file])).byteLength)
  assert.equal(officeOleBase64Size('AAAA'.repeat(1024 * 1024)), 3 * 1024 * 1024)
  assert.equal(officeOleBase64Size('AA=A'), -1)
  assert.throws(() => normalizeOfficeOleFile({ ...file, size: 2 }), { code: 'OLE_INVALID_BYTES' })
})
