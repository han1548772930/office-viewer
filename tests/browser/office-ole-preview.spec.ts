import { expect, test } from '@playwright/test'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { evaluateWorkbench } from './helpers/workbench-runtime'

const sources = '/@fs/' + fileURLToPath(new URL('../../packages/office-studio/src/features/attachments/', import.meta.url)).replace(/\\/gu, '/')

test('Office content preview encodes real BMP and GIF, reopens with white compositing and cancels in flight', async ({ page }) => {
  await page.goto('/')
  await page.waitForFunction(() => performance.getEntriesByType('resource').some(entry => /\/src\/runtime\.ts(?:\?|$)/u.test(entry.name)))
  const results = await evaluateWorkbench(page, async ({ studio }, base: string) => {
    const { convertOlePresentation } = await import(base + 'office-ole-preview.ts') as typeof import('../../packages/office-studio/src/features/attachments/office-ole-preview')
    const { readOfficeOleFile, officeOleDigest } = await import(base + 'office-ole-io.ts') as typeof import('../../packages/office-studio/src/features/attachments/office-ole-io')
    const canvas = document.createElement('canvas')
    canvas.width = 3
    canvas.height = 1
    const paint = canvas.getContext('2d')!
    paint.putImageData(new ImageData(Uint8ClampedArray.of(255, 0, 0, 255, 0, 0, 0, 128, 8, 9, 10, 0), 3, 1), 0, 0)
    const dataBase64 = canvas.toDataURL().split(',')[1]!
    const pixels = Uint8Array.from(atob(dataBase64), c => c.charCodeAt(0))
    const source = { name: 'preview.png', mimeType: 'image/png', size: pixels.length, sha256: await officeOleDigest(pixels), dataBase64 }
    const controller = new AbortController()
    const pending = convertOlePresentation(studio, 'preview-test', 1, source, 'image/bmp', controller.signal)
    controller.abort()
    const cancelled = await pending.then(() => false, error => error.name === 'AbortError')
    const images = []
    for (const mime of ['image/bmp', 'image/gif'] as const) {
      const output = await convertOlePresentation(studio, 'preview-test', 2, source, mime, new AbortController().signal)
      const bytes = await readOfficeOleFile(output)
      const image = await createImageBitmap(new Blob([bytes], { type: mime }))
      try {
        paint.clearRect(0, 0, 3, 1)
        paint.drawImage(image, 0, 0)
        images.push([output.mimeType, String.fromCharCode(...bytes.subarray(0, 2)), image.width, image.height, ...paint.getImageData(0, 0, 3, 1).data])
      } finally { image.close() }
    }
    const { validOleRaster } = await import(base + 'office-ole-preview-contract.ts') as typeof import('../../packages/office-studio/src/features/attachments/office-ole-preview-contract')
    const metafiles = []
    for (const mime of ['image/emf', 'image/x-wmf'] as const) {
      const output = await convertOlePresentation(studio, 'preview-test', 2, source, mime, new AbortController().signal)
      const bytes = await readOfficeOleFile(output), start = mime === 'image/emf' ? 208 : 136
      const before = validOleRaster(bytes, mime)
      bytes[mime === 'image/emf' ? 136 : 68] = 0
      metafiles.push([output.name, output.mimeType, before, validOleRaster(bytes, mime), ...bytes.slice(start, start + 12)])
    }
    return { images, cancelled, metafiles }
  }, sources)
  expect(results.cancelled).toBe(true)
  const bgr = [0, 0, 255, 127, 127, 127, 255, 255, 255, 0, 0, 0]
  expect(results.metafiles).toEqual([['preview.emf', 'image/emf', true, false, ...bgr], ['preview.wmf', 'image/x-wmf', true, false, ...bgr]])
  const frame = [3, 1, 255, 0, 0, 255, 127, 127, 127, 255, 255, 255, 255, 255]
  expect(results.images).toEqual([['image/bmp', 'BM', ...frame], ['image/gif', 'GI', ...frame]])
})

test('XLSX attachment edits and the displayed GIF survive native workbook save and reopening', async ({ page }) => {
  test.setTimeout(90000)
  await page.goto('/')
  await page.waitForFunction(() => performance.getEntriesByType('resource').some(entry => /\/src\/runtime\.ts(?:\?|$)/u.test(entry.name)))
  const fixture = readFileSync(new URL('../fixtures/office-ole-content.xlsx', import.meta.url)).toString('base64')
  const result = await evaluateWorkbench(page, async ({ studio }, { base, fixture }: { base: string; fixture: string }) => {
    const { createEmbeddedOfficeStudio } = await import(base + '../../api/office-studio.ts') as typeof import('../../packages/office-studio/src/api/office-studio')
    const { bindSheetPrintEditor } = await import(base + '../../api/sheet-print-editors.ts') as typeof import('../../packages/office-studio/src/api/sheet-print-editors')
    const { officeOleFor } = await import(base + 'office-ole-runtime.ts') as typeof import('../../packages/office-studio/src/features/attachments/office-ole-runtime')
    const { OFFICE_OLE_COMMANDS } = await import(base + 'office-ole-commands.ts') as typeof import('../../packages/office-studio/src/features/attachments/office-ole-commands')
    const { officeOleCarriers } = await import(base + 'office-ole-carriers.ts') as typeof import('../../packages/office-studio/src/features/attachments/office-ole-carriers')
    const { readOfficeOleResource } = await import(base + 'office-ole-resource.ts') as typeof import('../../packages/office-studio/src/features/attachments/office-ole-resource')
    async function open(file: File) {
      const parser = studio.createParserClient()
      try {
        const source = await parser.parse(file, { unitId: crypto.randomUUID() })
        if (source.kind !== 'workbook') throw new Error('Expected workbook')
        return createEmbeddedOfficeStudio(studio, { workbook: source.model })
      } finally { parser.dispose() }
    }
    function projection(api: typeof studio) {
      const unitId = api.activeWorkbookId!, model = api.getWorkbookModel(unitId)!
      const carrier = officeOleCarriers(model)[0]
      if (carrier?.kind !== 'sheet') throw new Error('Missing sheet attachment')
      const image = carrier.shape.shapeData?.fill?.picture?.resource
      const files = Object.values(readOfficeOleResource(model).files)
      const gif = files.find(file => file.mimeType === 'image/gif')
      return { target: { unitId, carrierId: carrier.id }, hash: carrier.occurrence.attachmentId,
        sameImage: !!gif?.dataBase64 && image?.source === 'data:image/gif;base64,' + gif.dataBase64, width: image?.width, height: image?.height }
    }
    async function edit(api: typeof studio) {
      await api.executeCommand(OFFICE_OLE_COMMANDS.editWorkbook, projection(api).target)
      const preview = officeOleFor(api).previewState.value
      if (preview?.kind !== 'edit-workbook') throw new Error('Expected workbook editor')
      return preview
    }
    const parent = await open(new File([Uint8Array.from(atob(fixture), ch => ch.charCodeAt(0))], 'carrier.xlsx'))
    try {
      const before = projection(parent), child = await edit(parent)
      const first = child.studio.getWorkbookModel(child.unitId)!.sheets[0]!.name
      child.studio.commitWorkbook(child.unitId, 'Rename', draft => { draft.sheets[0]!.name = 'After' })
      const canvas = document.createElement('canvas')
      canvas.width = 4; canvas.height = 3
      canvas.getContext('2d')!.fillRect(0, 0, 4, 3)
      bindSheetPrintEditor(child.studio, child.unitId, { execute: () => false, getScreenshot: () => canvas.toDataURL() })
      await parent.executeCommand(OFFICE_OLE_COMMANDS.saveWorkbook, before.target)
      const saved = projection(parent)
      const writer = parent.createWriterClient()
      try {
        const output = await writer.exportModel('workbook', parent.getWorkbookModel(before.target.unitId)!, { format: 'xlsx' })
        const reopened = await open(new File([new Uint8Array(output.bytes)], 'reopened.xlsx'))
        try {
          const restored = projection(reopened), other = await edit(reopened)
          const sheet = other.studio.getWorkbookModel(other.unitId)!.sheets[0]!
          return { before, saved, restored, first, name: sheet.name, value: sheet.cells['0:0']?.value }
        } finally { reopened.dispose() }
      } finally { writer.dispose() }
    } finally { parent.dispose() }
  }, { base: sources, fixture })
  expect(result.first).toBe('Original')
  expect(result.name).toBe('After')
  expect(result.value).toBe(37)
  expect(result.before).toMatchObject({ width: 1, height: 1, sameImage: true })
  expect(result.saved.hash).not.toEqual(result.before.hash)
  for (const state of [result.saved, result.restored]) expect(state).toMatchObject({ hash: result.saved.hash, width: 4, height: 3, sameImage: true })
})
