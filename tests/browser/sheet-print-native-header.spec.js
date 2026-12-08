import { expect, test } from '@playwright/test'
import { readFile } from 'node:fs/promises'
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

if (process.env.OFFICE_NATIVE_HEADER_SAMPLE) test('original header logo remains blocked by invalid area until the area is explicitly replaced', async ({ page }) => {
  const path = process.env.OFFICE_NATIVE_HEADER_SAMPLE, bytes = await readFile(path)
  await page.goto(fixture); await page.waitForFunction(() => !!window.nativeHeaderFixture)
  const original = await page.evaluate(({ bytes, name }) => window.nativeHeaderFixture.load(bytes, name), { bytes: [...bytes], name: path.split(/[\\/]/).at(-1) })
  expect(original.unresolved).toContain('SHEET_PRINT_NATIVE_DYNAMIC_AREA')
  expect(original.source.nativeHeaderFooter.pictures.LH).toMatchObject({ width: 143, height: 41 })
  const prepared = await page.evaluate(() => window.nativeHeaderFixture.prepare())
  expect(prepared.pages).toBe(1)
  const before = await page.evaluate(() => window.nativeHeaderFixture.render('canvas2d', 0))
  expect(before.pictures[0].ink).toBeGreaterThan(200)
  const reopened = await page.evaluate(() => window.nativeHeaderFixture.roundtrip())
  expect(reopened.source.headerFooterDrawing.images[0].dataBase64).toBe(original.source.native.headerFooterDrawing.images[0].dataBase64)
  const after = await page.evaluate(() => window.nativeHeaderFixture.render('webgpu', 0))
  expect(after.backend).toBe('webgpu'); expect(after.pictures[0].ink).toBeGreaterThan(200)
  expect(await page.evaluate(() => window.nativeHeaderFixture.dispose())).toEqual({ frames: 0, canvases: 0 })
})
