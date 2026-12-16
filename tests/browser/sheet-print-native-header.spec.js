import { expect, test } from '@playwright/test'
import { readFile, writeFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'

const fixture = '/@fs/' + fileURLToPath(new URL('../../packages/office-studio/tests/fixtures/sheet-print-native-header.html', import.meta.url)).replaceAll('\\', '/')
test('native header picture survives real Worker IO, both Canvas backends and print output', async ({ page }) => {
  const bytes = await readFile(new URL('../fixtures/exchange/native-header-picture.xlsx', import.meta.url)), errors = []
  page.on('pageerror', error => errors.push(error.message))
  await page.goto(fixture); await page.waitForFunction(() => !!window.nativeHeaderFixture)
  const source = await page.evaluate(bytes => window.nativeHeaderFixture.load(bytes, 'native-header.xlsx'), [...bytes])
  expect(source.source.nativeHeaderFooter.pictures.LH.width).toBeCloseTo(160 / 3)
  expect(await page.evaluate(() => window.nativeHeaderFixture.prepare(true))).toMatchObject({ pages: 3 })
  const first = await page.evaluate(() => window.nativeHeaderFixture.render('canvas2d', 0))
  expect(first.texts).toContain('First'); expect(first.pictures).toHaveLength(0)
  const even = await page.evaluate(() => window.nativeHeaderFixture.render('canvas2d', 1))
  expect(even.texts).toContain('Even'); expect(even.pictures).toHaveLength(0)
  for (const backend of ['canvas2d', 'webgpu']) {
    const rendered = await page.evaluate(backend => window.nativeHeaderFixture.render(backend, 2), backend)
    expect(rendered.backend).toBe(backend); expect(rendered.pictures).toHaveLength(1)
    expect(rendered.pictures[0].width).toBeCloseTo(160 / 3); expect(rendered.pictures[0].ink).toBeGreaterThan(500)
  }
  const printed = await page.evaluate(() => window.nativeHeaderFixture.output())
  expect(printed).toHaveLength(3); expect(printed[2].ink).toBeGreaterThan(500)
  await expect(page.locator('iframe')).toHaveCount(0)
  const reopened = await page.evaluate(() => window.nativeHeaderFixture.roundtrip())
  expect(reopened.header.pictures.LH.width).toBeCloseTo(160 / 3)
  expect(reopened.source.headerFooterDrawing.images[0].dataBase64).toBe(source.source.native.headerFooterDrawing.images[0].dataBase64)
  const final = await page.evaluate(() => window.nativeHeaderFixture.render('canvas2d', 2))
  expect(final.pictures[0].ink).toBeGreaterThan(500)
  expect(await page.evaluate(() => window.nativeHeaderFixture.dispose())).toEqual({ frames: 0, canvases: 0 })
  expect(errors).toEqual([])
})

test('native VML crop excludes the red source half on both print backends', async ({ page }) => {
  const bytes = await readFile(new URL('../fixtures/exchange/native-header-crop.xlsx', import.meta.url))
  await page.goto(fixture); await page.waitForFunction(() => !!window.nativeHeaderFixture)
  await page.evaluate(bytes => window.nativeHeaderFixture.load(bytes, 'header-crop.xlsx'), [...bytes])
  await page.evaluate(() => window.nativeHeaderFixture.prepare(true))
  for (const backend of ['canvas2d', 'webgpu']) {
    const actual = await page.evaluate(backend => window.nativeHeaderFixture.render(backend, 2), backend)
    expect(actual.backend).toBe(backend); expect(actual.pictures[0].green).toBeGreaterThan(1000)
    expect(actual.pictures[0].red).toBe(0)
  }
  expect(await page.evaluate(() => window.nativeHeaderFixture.dispose())).toEqual({ frames: 0, canvases: 0 })
})

test('native font tokens keep independent name and style through Worker IO and rendering', async ({ page }) => {
  const bytes = await readFile(new URL('../fixtures/exchange/native-header-font-tokens.xlsx', import.meta.url))
  await page.goto(fixture); await page.waitForFunction(() => !!window.nativeHeaderFixture)
  const source = await page.evaluate(bytes => window.nativeHeaderFixture.load(bytes, 'font-tokens.xlsx'), [...bytes])
  const runs = source.source.nativeHeaderFooter.sections.oddHeader[1]
  expect(runs.map(({ text, fontFamily, bold, italic }) => ({ text, fontFamily, bold, italic }))).toEqual([
    { text: 'NameOnly', fontFamily: 'Calibri', bold: true, italic: true },
    { text: 'Reset', fontFamily: 'Calibri', bold: false, italic: false },
    { text: 'Default', fontFamily: 'Arial', bold: false, italic: true },
    { text: 'Both', fontFamily: 'Arial', bold: true, italic: true },
  ])
  await page.evaluate(() => window.nativeHeaderFixture.prepare(true))
  const before = await page.evaluate(() => window.nativeHeaderFixture.render('canvas2d', 0))
  expect(before.textLayout.find(command => command.text === 'NameOnly').font).toMatch(/^italic bold .*Calibri/)
  expect(before.textLayout.find(command => command.text === 'Reset').font).not.toMatch(/italic|bold/)
  const reopened = await page.evaluate(() => window.nativeHeaderFixture.roundtrip())
  expect(reopened.header.sections.oddHeader[1]).toEqual(runs)
  const after = await page.evaluate(() => window.nativeHeaderFixture.render('webgpu', 0))
  expect(after.backend).toBe('webgpu'); expect(after.textLayout).toEqual(before.textLayout)
  expect(await page.evaluate(() => window.nativeHeaderFixture.dispose())).toEqual({ frames: 0, canvases: 0 })
})

test('plain native header retains its physical margin without an unresolved warning', async ({ page }) => {
  const bytes = await readFile(new URL('../fixtures/exchange/native-header-plain.xlsx', import.meta.url))
  await page.goto(fixture); await page.waitForFunction(() => !!window.nativeHeaderFixture)
  const source = await page.evaluate(bytes => window.nativeHeaderFixture.load(bytes, 'plain-header.xlsx'), [...bytes])
  expect(source.unresolved).toEqual([])
  const prepared = await page.evaluate(() => window.nativeHeaderFixture.prepare(true))
  expect(prepared.header.headerMargin).toBeCloseTo(14.4)
  const before = await page.evaluate(() => window.nativeHeaderFixture.render('canvas2d', 0))
  expect(before.textLayout.find(command => command.text === 'Native plain').clip.y).toBeCloseTo(14.4)
  const reopened = await page.evaluate(() => window.nativeHeaderFixture.roundtrip())
  expect(reopened.header).toEqual(prepared.header)
  const after = await page.evaluate(() => window.nativeHeaderFixture.render('webgpu', 0))
  expect(after.backend).toBe('webgpu'); expect(after.textLayout).toEqual(before.textLayout)
  expect(await page.evaluate(() => window.nativeHeaderFixture.dispose())).toEqual({ frames: 0, canvases: 0 })
})

test('print output encodes the colored native header from the current WebGPU frame', async ({ page }) => {
  const bytes = await readFile(new URL('../fixtures/exchange/native-header-crop.xlsx', import.meta.url))
  await page.goto(fixture); await page.waitForFunction(() => !!window.nativeHeaderFixture)
  await page.evaluate(bytes => window.nativeHeaderFixture.load(bytes, 'print-header-crop.xlsx'), [...bytes])
  await page.evaluate(() => window.nativeHeaderFixture.prepare(true))
  const backend = await page.evaluate(() => window.nativeHeaderFixture.render('webgpu', 2))
  expect(backend.backend).toBe('webgpu')
  const printed = await page.evaluate(() => window.nativeHeaderFixture.output())
  expect(printed).toHaveLength(3)
  expect(printed[2].green).toBeGreaterThan(500)
  expect(await page.evaluate(() => window.nativeHeaderFixture.dispose())).toEqual({ frames: 0, canvases: 0 })
})

if (process.env.OFFICE_NATIVE_HEADER_EXCEL_SOURCE) test('exports the Excel-authored native header workbook with the production Worker', async ({ page }, testInfo) => {
  const bytes = await readFile(process.env.OFFICE_NATIVE_HEADER_EXCEL_SOURCE)
  await page.goto(fixture); await page.waitForFunction(() => !!window.nativeHeaderFixture)
  await page.evaluate(bytes => window.nativeHeaderFixture.load(bytes, 'native-header-crop.xlsx'), [...bytes])
  const exported = await page.evaluate(() => window.nativeHeaderFixture.exportBytes())
  expect(exported.slice(0, 4)).toEqual([0x50, 0x4b, 0x03, 0x04])
  await writeFile(testInfo.outputPath('exported-native-header.xlsx'), Uint8Array.from(exported))
  await page.evaluate(() => window.nativeHeaderFixture.dispose())
})

if (process.env.OFFICE_NATIVE_HEADER_EXCEL_REIMPORT) test('retains native page variants and the cropped header picture after Excel re-saves', async ({ page }) => {
  const bytes = await readFile(process.env.OFFICE_NATIVE_HEADER_EXCEL_REIMPORT)
  await page.goto(fixture); await page.waitForFunction(() => !!window.nativeHeaderFixture)
  const imported = await page.evaluate(bytes => window.nativeHeaderFixture.load(bytes, 'excel-native-header.xlsx'), [...bytes])
  const prepared = await page.evaluate(() => window.nativeHeaderFixture.prepare(true))
  expect(prepared).toMatchObject({ pages: 3, header: { differentFirst: true, differentOddEven: true,
    scaleWithDoc: false, alignWithMargins: true } })
  expect(prepared.header.headerMargin).toBeCloseTo(14.4)
  expect(prepared.header.pictures.LH.crop[0]).toBeCloseTo(0.6, 3)
  expect(imported.source.native.headerFooterDrawing.images[0].contentType).toBe('image/png')
  const first = await page.evaluate(() => window.nativeHeaderFixture.render('canvas2d', 0))
  const even = await page.evaluate(() => window.nativeHeaderFixture.render('canvas2d', 1))
  const odd = await page.evaluate(() => window.nativeHeaderFixture.render('webgpu', 2))
  expect(first.texts).toContain('First'); expect(even.texts).toContain('Even')
  expect(first.pictures).toHaveLength(0); expect(even.pictures).toHaveLength(0)
  expect(odd.backend).toBe('webgpu'); expect(odd.texts).toContain('5')
  expect(odd.pictures[0]).toMatchObject({ red: 0 })
  expect(odd.pictures[0].green).toBeGreaterThan(400)
  expect(await page.evaluate(() => window.nativeHeaderFixture.dispose())).toEqual({ frames: 0, canvases: 0 })
})

test('synthetic header logo remains blocked by invalid area until replacement and reopens on WebGPU', async ({ page }) => {
  await verifyInvalidArea(page, fileURLToPath(new URL('../fixtures/exchange/native-header-invalid-area.xlsx', import.meta.url)))
})

if (process.env.OFFICE_NATIVE_HEADER_SAMPLE) test('original header logo remains blocked by invalid area until the area is explicitly replaced', async ({ page }) => {
  await verifyInvalidArea(page, process.env.OFFICE_NATIVE_HEADER_SAMPLE)
})

async function verifyInvalidArea(page, path) {
  const bytes = await readFile(path)
  await page.goto(fixture); await page.waitForFunction(() => !!window.nativeHeaderFixture)
  const original = await page.evaluate(({ bytes, name }) => window.nativeHeaderFixture.load(bytes, name), { bytes: [...bytes], name: path.split(/[\\/]/).at(-1) })
  expect(original.unresolved).toContain('SHEET_PRINT_NATIVE_DYNAMIC_AREA')
  expect(original.source.nativeHeaderFooter.pictures.LH).toMatchObject({ width: 143, height: 41 })
  await expect(page.evaluate(() => window.nativeHeaderFixture.prepareOriginal())).rejects.toThrow(/SHEET_PRINT_NATIVE_DYNAMIC_AREA/)
  const prepared = await page.evaluate(() => window.nativeHeaderFixture.prepare())
  expect(prepared.pages).toBe(1)
  const before = await page.evaluate(() => window.nativeHeaderFixture.render('canvas2d', 0))
  expect(before.pictures[0].ink).toBeGreaterThan(200)
  const reopened = await page.evaluate(() => window.nativeHeaderFixture.roundtrip())
  expect(reopened.source.headerFooterDrawing.images[0].dataBase64).toBe(original.source.native.headerFooterDrawing.images[0].dataBase64)
  const after = await page.evaluate(() => window.nativeHeaderFixture.render('webgpu', 0))
  expect(after.backend).toBe('webgpu'); expect(after.pictures[0].ink).toBeGreaterThan(200)
  expect(await page.evaluate(() => window.nativeHeaderFixture.dispose())).toEqual({ frames: 0, canvases: 0 })
}
