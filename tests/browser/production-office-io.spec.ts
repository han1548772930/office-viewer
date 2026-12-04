import { expect, test, type Page, type TestInfo } from '@playwright/test'
import { createHash } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { inflateRawSync } from 'node:zlib'
import { wasmTaskFixture } from './wasm-task-fixtures.ts'
import type { NumericStatistics } from '../../packages/office-studio/src/compute/protocol.ts'

type Resource = { path: string; status: number; contentType: string }

test('imported CSV records retain multiline text, numeric scalars and formula-like text after native XLSX reopen', async ({ page }) => {
  await page.goto('/')
  const moduleUrl = (relative: string) => '/@fs/' + fileURLToPath(new URL(relative, import.meta.url)).replaceAll('\\', '/')
  const result = await page.evaluate(async ({ sdkUrl, adapterUrl, writeContext }) => {
    const { OfficeStudio, FOffice, createBlankWorkbook } = await import(sdkUrl)
    const { parseOfficeFile } = await import(adapterUrl)
    const workbook = createBlankWorkbook(); workbook.calculationMode = 'manual'
    const studio = new OfficeStudio({ workbook }), api = FOffice.newAPI(studio), book = api.getActiveWorkbook()
    try {
      await book.getActiveSheet().getRange('C4').importText('"北\r\n京";"1.234,5"\r\n"=1+1";"x""y"\r\n', { delimiter: 4, decimalSeparator: ',', groupSeparator: '.' })
      const writer = await import(new URL('/wasm-writer/office_writer.js', location.href).href); await writer.default()
      const output = await writer.write_office_utf8('workbook', new TextEncoder().encode(JSON.stringify(book.save())), writeContext, { format: 'xlsx' })
      try {
        const reopened = await parseOfficeFile(new File([output.copy_bytes()], 'imported-records.xlsx'))
        if (reopened.kind !== 'workbook') throw new Error('Expected workbook')
        return { cells: reopened.model.sheets[0].cells }
      } finally { output.free() }
    } finally { studio.dispose() }
  }, { sdkUrl: moduleUrl('../../packages/office-studio/src/index.ts'), adapterUrl: moduleUrl('../../packages/office-studio/src/services/wasmAdapter.ts'),
    writeContext: wasmTaskFixture('export', 'text-import-write') })
  expect(result.cells['3:2'].value).toBe('北\r\n京'); expect(result.cells['3:3'].value).toBe(1234.5)
  expect(result.cells['4:2'].value).toBe('=1+1'); expect(result.cells['4:2'].formula ?? null).toBeNull(); expect(result.cells['4:3'].value).toBe('x"y')
})

// Unrun Solver persistence draft: existing production writer/parser, no SDK.
test('native XLSX Solver names retain local scope and reload editable constraints', async ({ page }) => {
  await page.goto('/')
  const moduleUrl = (relative: string) => '/@fs/' + fileURLToPath(new URL(relative, import.meta.url)).replaceAll('\\', '/')
  const result = await page.evaluate(async ({ writeContext, modelUrl, persistenceUrl, adapterUrl }) => {
    const { createBlankWorkbook, createCell } = await import(modelUrl)
    const { writeSheetSolverSettings, readSheetSolverSettings } = await import(persistenceUrl)
    const { parseOfficeFile } = await import(adapterUrl)
    const writer = await import(new URL('/wasm-writer/office_writer.js', location.href).href); await writer.default()
    const book = createBlankWorkbook(), sheet = book.sheets[0]; sheet.name = "Plan O'Brien"
    sheet.cells = { '0:0': createCell(0,0,2), '0:1': { ...createCell(0,1,6), formula: '=A1*3' } }
    const address = (column: number) => ({ sheetId: sheet.id, row: 0, column })
    writeSheetSolverSettings(book, { objective: address(1), changingCells: [address(0)], optimize: 'max', targetValue: 0,
      constraints: [{ left: address(0), relation: '<=', right: 2 }], nonNegative: true, precision: 1e-6, automaticScaling: false, maxIterations: 1000, maxTimeSeconds: 120 })
    const output = await writer.write_office_utf8('workbook', new TextEncoder().encode(JSON.stringify(book)), writeContext, { format: 'xlsx' })
    try {
      const parsed = await parseOfficeFile(new File([output.copy_bytes()], 'solver-roundtrip.xlsx'))
      if (parsed.kind !== 'workbook') throw new Error('Expected workbook')
      const restored = readSheetSolverSettings(parsed.model, parsed.model.sheets[0].id)
      return { name: parsed.model.sheets[0].name, settings: restored, sheetId: parsed.model.sheets[0].id }
    } finally { output.free() }
  }, { writeContext: wasmTaskFixture('export', 'solver-write'), modelUrl: moduleUrl('../../packages/office-studio/src/domain/model.ts'),
    persistenceUrl: moduleUrl('../../packages/office-studio/src/features/sheet-workbench/sheet-solver-persistence.ts'),
    adapterUrl: moduleUrl('../../packages/office-studio/src/services/wasmAdapter.ts') })
  expect(result.name).toBe("Plan O'Brien")
  expect(result.settings.objective).toEqual({ sheetId: result.sheetId, row: 0, column: 1 })
  expect(result.settings.changingCells).toEqual([{ sheetId: result.sheetId, row: 0, column: 0 }])
  expect(result.settings.constraints).toEqual([{ left: { sheetId: result.sheetId, row: 0, column: 0 }, relation: '<=', right: 2 }])
})

async function selectOfficeFile(page: Page, file: string | { name: string; mimeType: string; buffer: Buffer }): Promise<void> {
  // Upload owns the native chooser; exercise the visible Open action.
  const chooser = page.waitForEvent('filechooser')
  await page.getByRole('button', { name: '打开 Office 文件', exact: true }).click()
  await (await chooser).setFiles(file)
}

function trackResources(page: Page): Resource[] {
  const resources: Resource[] = []
  page.on('response', (response) => {
    const path = new URL(response.url()).pathname
    if (/^\/(?:wasm|wasm-writer|compute)\//u.test(path)) resources.push({ path, status: response.status(), contentType: response.headers()['content-type'] ?? '' })
  })
  return resources
}

/** Inspect actual ZIP entries using Node's independent DEFLATE implementation. */
function officePart(bytes: Buffer, expected: string): string {
  const minimum = Math.max(0, bytes.length - 65_557)
  let end = bytes.length - 22
  while (end >= minimum && bytes.readUInt32LE(end) !== 0x06054b50) end--
  if (end < minimum) throw new Error('Office download has no ZIP central directory')
  let cursor = bytes.readUInt32LE(end + 16)
  const entries = bytes.readUInt16LE(end + 10)
  for (let index = 0; index < entries; index++) {
    if (bytes.readUInt32LE(cursor) !== 0x02014b50) throw new Error('Invalid ZIP central directory entry')
    const method = bytes.readUInt16LE(cursor + 10)
    const size = bytes.readUInt32LE(cursor + 20)
    const nameLength = bytes.readUInt16LE(cursor + 28)
    const extraLength = bytes.readUInt16LE(cursor + 30)
    const commentLength = bytes.readUInt16LE(cursor + 32)
    const name = bytes.subarray(cursor + 46, cursor + 46 + nameLength).toString('utf8')
    if (name === expected) {
      const local = bytes.readUInt32LE(cursor + 42)
      if (bytes.readUInt32LE(local) !== 0x04034b50) throw new Error('Invalid ZIP local entry')
      const offset = local + 30 + bytes.readUInt16LE(local + 26) + bytes.readUInt16LE(local + 28)
      const data = bytes.subarray(offset, offset + size)
      if (method === 0) return data.toString('utf8')
      if (method === 8) return inflateRawSync(data).toString('utf8')
      throw new Error(`Unsupported ZIP method ${method}`)
    }
    cursor += 46 + nameLength + extraLength + commentLength
  }
  throw new Error(`Missing Office part ${expected}`)
}

async function copyDocumentText(page: Page): Promise<string> {
  const bridge = page.getByRole('textbox', { name: '文档文字输入', exact: true })
  await bridge.focus()
  await bridge.press('Control+A')
  const text = await bridge.evaluate((element) => {
    const clipboard = new DataTransfer()
    element.dispatchEvent(new ClipboardEvent('copy', { bubbles: true, cancelable: true, clipboardData: clipboard }))
    return clipboard.getData('text/plain')
  })
  await bridge.press('ArrowLeft')
  return text
}

async function diagnostics(page: Page): Promise<string[]> {
  await page.getByRole('button', { name: '文件菜单', exact: true }).click()
  await page.getByRole('menuitem', { name: /^解析诊断/u }).click()
  const dialog = page.getByRole('dialog', { name: '解析诊断', exact: true })
  await expect(dialog).toBeVisible()
  const messages = await dialog.locator('.workspace-diagnostics li').allTextContents()
  await dialog.locator('.ant-modal-close').click()
  await expect(dialog).toBeHidden()
  return messages
}

async function saveDownload(page: Page): Promise<{ bytes: Buffer; name: string }> {
  const downloadPromise = page.waitForEvent('download')
  await page.getByRole('button', { name: '保存 Office 文件', exact: true }).click()
  const download = await downloadPromise
  const path = await download.path()
  if (!path) throw new Error('The Office download has no local artifact')
  const bytes = await readFile(path)
  expect(bytes.subarray(0, 4).toString('hex')).toBe('504b0304')
  await download.saveAs(test.info().outputPath(`exported-${download.suggestedFilename()}`))
  return { bytes, name: download.suggestedFilename() }
}

async function attachEvidence(testInfo: TestInfo, value: Record<string, unknown>): Promise<void> {
  await testInfo.attach('production-office-evidence.json', { body: Buffer.from(JSON.stringify(value, null, 2)), contentType: 'application/json' })
}

function expectRealParserAndWriter(resources: Resource[]): void {
  for (const path of ['/wasm/office_parser.js', '/wasm/office_parser_bg.wasm', '/wasm-writer/office_writer.js', '/wasm-writer/office_writer_bg.wasm']) {
    expect(resources.some((resource) => resource.path === path && resource.status === 200), path).toBe(true)
  }
}

// Deferred: exercises the imported C++ behavior through the real parser WASM,
// editor input and XLSX writer, then reopens the actual downloaded package.
test('CSV separator declaration imports fields, edits and reopens through native XLSX', async ({ page }) => {
  await page.goto('/')
  await selectOfficeFile(page, { name: 'declared.csv', mimeType: 'text/csv',
    buffer: Buffer.from('\ufeffsep=;\r\nName;Value\r\n"north;south";42\r\n', 'utf8') })
  const address = page.getByRole('textbox', { name: '名称框', exact: true })
  const formula = page.getByRole('textbox', { name: '公式编辑', exact: true })
  await expect(address).toBeVisible()
  for (const [cell, value] of [['A1', 'Name'], ['B1', 'Value'], ['A2', 'north;south'], ['B2', '42']]) {
    await address.fill(cell!); await address.press('Enter'); await expect(formula).toHaveValue(value!)
  }
  await formula.fill('43'); await formula.press('Enter')
  const saved = await saveDownload(page)
  await selectOfficeFile(page, { name: saved.name, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: saved.bytes })
  await address.fill('A2'); await address.press('Enter'); await expect(formula).toHaveValue('north;south')
  await address.fill('B2'); await address.press('Enter'); await expect(formula).toHaveValue('43')
})

test('remove duplicates runs through compute WASM and retains results in a native XLSX reopen', async ({ page }, testInfo) => {
  const resources = trackResources(page)
  await page.goto('/')
  await selectOfficeFile(page, { name: 'duplicates.csv', mimeType: 'text/csv',
    buffer: Buffer.from('Key,Value,Outside\r\na,10,x\r\na,20,y\r\nb,30,z\r\n', 'utf8') })
  const address = page.getByRole('textbox', { name: '名称框', exact: true }), formula = page.getByRole('textbox', { name: '公式编辑', exact: true })
  await address.fill('A1:B4'); await address.press('Enter')
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.getByRole('button', { name: '删除重复项', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '删除重复项', exact: true })
  await dialog.getByRole('radio', { name: '保持当前选区', exact: true }).check()
  await dialog.getByRole('checkbox', { name: '数据包含标题行', exact: true }).check()
  await dialog.getByRole('checkbox', { name: 'B · Value', exact: true }).uncheck()
  await dialog.getByRole('button', { name: '确定', exact: true }).click(); await expect(dialog).toBeHidden()
  await address.fill('A3'); await address.press('Enter'); await expect(formula).toHaveValue('b')
  const saved = await saveDownload(page)
  await selectOfficeFile(page, { name: saved.name, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: saved.bytes })
  for (const [cell, value] of [['A1', 'Key'], ['A2', 'a'], ['A3', 'b'], ['B3', '30'], ['A4', ''], ['C4', 'z']]) {
    await address.fill(cell!); await address.press('Enter'); await expect(formula).toHaveValue(value!)
  }
  for (const path of ['/compute/office_compute.js', '/compute/office_compute_bg.wasm']) expect(resources.some(resource => resource.path === path && resource.status === 200), path).toBe(true)
  await attachEvidence(testInfo, { runtime: 'real compute/parser/writer WASM', resources, download: saved.name,
    sha256: createHash('sha256').update(saved.bytes).digest('hex'), limitation: 'This sample does not cover all table/merge/comment/filter combinations or large-file performance.' })
})

test('adapted ONLYOFFICE source, modification notice and license are visible from settings', async ({ page }) => {
  await page.goto('/')
  await page.locator('.workspace-settings-trigger').click()
  await page.getByRole('menuitem', { name: '开源声明 / Open source notices', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '开源声明 / Open source notices', exact: true })
  await expect(dialog).toBeVisible()
  await expect(dialog.locator('pre')).toContainText('17bd0351dd86be42e98382086938e18969a4e7ab')
  await dialog.getByText('AGPLv3 许可证 / License', { exact: true }).click()
  await expect(dialog.locator('pre').filter({ hasText: 'GNU AFFERO GENERAL PUBLIC LICENSE' })).toBeVisible()
  await dialog.getByRole('button', { name: '关闭 / Close', exact: true }).click()
  await expect(dialog).toBeHidden()
})

test('production workbench boots with the complete code lexer before language plugins run', async ({ page }) => {
  const errors: string[] = []
  page.on('pageerror', error => errors.push(error.message))
  await page.goto('/')
  await expect(page.getByRole('button', { name: '打开 Office 文件', exact: true })).toBeVisible()
  const lexer = await page.evaluate(() => {
    type PrismRuntime = { manual: boolean; disableWorkerMessageHandler: boolean; languages: Record<string, unknown>;
      tokenize(source: string, grammar: unknown): unknown[] }
    const prism = (globalThis as typeof globalThis & { Prism?: PrismRuntime }).Prism
    if (!prism?.languages) return undefined
    return { manual: prism.manual, disableWorkerMessageHandler: prism.disableWorkerMessageHandler,
      languages: ['markup', 'javascript', 'typescript', 'json', 'yaml', 'markdown', 'sql', 'bash', 'python',
        'java', 'c', 'cpp', 'csharp', 'go', 'rust', 'ruby', 'php', 'swift', 'kotlin'].filter(language => !!prism.languages[language]),
      typescript: prism.tokenize('const answer: number = 42;', prism.languages.typescript) }
  })
  expect(lexer?.manual).toBe(true)
  expect(lexer?.disableWorkerMessageHandler).toBe(true)
  expect(lexer?.languages).toHaveLength(19)
  expect(lexer?.typescript).toEqual(expect.arrayContaining([expect.objectContaining({ type: 'keyword', content: 'const' }),
    expect.objectContaining({ type: 'number', content: '42' })]))
  expect(errors).toEqual([])
})

test('production DOCX import, Canvas edit, real file download and reimport retain edited text', async ({ page }, testInfo) => {
  const resources = trackResources(page)
  const errors: string[] = []
  page.on('pageerror', (error) => errors.push(error.message))
  const sourcePath = fileURLToPath(new URL('../fixtures/exchange/exchange-synthetic-docs.docx', import.meta.url))
  const source = await readFile(sourcePath)
  await page.goto('/')
  await selectOfficeFile(page, sourcePath)
  await expect(page.locator('.document-workbench')).toBeVisible()
  await expect(page.getByRole('button', { name: '重命名当前文件', exact: true })).toHaveText('exchange-synthetic-docs.docx')
  await expect.poll(() => copyDocumentText(page)).toContain('Exchange Synthetic Document')
  const before = await copyDocumentText(page)
  expect(before).toContain('Fictional data table')
  const importDiagnostics = await diagnostics(page)
  const marker = '生产文档回环验证-'
  const bridge = page.getByRole('textbox', { name: '文档文字输入', exact: true })
  await bridge.focus()
  await bridge.press('Control+Home')
  await bridge.pressSequentially(marker)
  await expect.poll(() => copyDocumentText(page)).toContain(marker)
  const downloaded = await saveDownload(page)
  expect(downloaded.name).toMatch(/\.docx$/iu)
  const body = officePart(downloaded.bytes, 'word/document.xml')
  expect(body.replace(/<[^>]*>/gu, '')).toContain(marker)
  expect(body).toContain('Exchange Synthetic Document')
  expect(officePart(downloaded.bytes, '[Content_Types].xml')).toContain('wordprocessingml.document.main+xml')
  await selectOfficeFile(page, { name: downloaded.name, mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: downloaded.bytes })
  await expect(page.locator('.workspace-task-strip')).toBeHidden()
  await expect.poll(() => copyDocumentText(page)).toContain(marker)
  const reimported = await copyDocumentText(page)
  expect(reimported).toContain('Fictional data table')
  expectRealParserAndWriter(resources)
  expect(errors).toEqual([])
  await attachEvidence(testInfo, { format: 'DOCX', sourceSha256: createHash('sha256').update(source).digest('hex'), downloadSha256: createHash('sha256').update(downloaded.bytes).digest('hex'), downloadedBytes: downloaded.bytes.length, importDiagnostics, reimportDiagnostics: await diagnostics(page), resources, before, reimported, independentReader: 'Node ZIP/DEFLATE XML inspection; full Office application fidelity remains unverified' })
})

test('production DOCX numbering roundtrip retains unchecked and checked checklist labels', async ({ page }) => {
  await page.goto('/')
  const labels = await page.evaluate(async ({ writeContext, parseContext }) => {
    const writerURL = new URL('/wasm-writer/office_writer.js', location.href).href
    const parserURL = new URL('/wasm/office_parser.js', location.href).href
    const writer = await import(writerURL)
    const parser = await import(parserURL)
    await writer.default()
    await parser.default()
    if (writer.writer_protocol_version() !== 2 || parser.parser_protocol_version() !== 2) throw new Error('Office WASM protocol mismatch')
    const model = {
      kind: 'document',
      name: 'Checklist roundtrip',
      blocks: [
        { id: 'unchecked', type: 'checklist', level: 0, checklist: { listId: 'tasks', checked: false }, runs: [{ text: 'Prepare files' }] },
        { id: 'checked', type: 'checklist', level: 0, checklist: { listId: 'tasks', checked: true }, runs: [{ text: 'Review changes' }] },
      ],
    }
    const output = await writer.write_office_utf8('document', new TextEncoder().encode(JSON.stringify(model)), writeContext, { format: 'docx' })
    try {
      const bytes = output.copy_bytes()
      const metadata = output.metadata()
      if (metadata.context.requestId !== writeContext.requestId) throw new Error('Writer returned a different task')
      const parsed = await parser.parse_document(bytes, 'checklist-roundtrip.docx', parseContext)
      if (parsed.context.requestId !== parseContext.requestId) throw new Error('Parser returned a different task')
      return parsed.envelope.payload.data.blocks.map((block: { details?: { listLabel?: string } }) => block.details?.listLabel)
    } finally { output.free() }
  }, { writeContext: wasmTaskFixture('export', 'checklist-write'), parseContext: wasmTaskFixture('parse', 'checklist-parse') })
  expect(labels).toEqual(['☐', '☑'])
})

test('production XLSX import, pending formula-bar edit, save and reimport retain cell data and formulas', async ({ page }, testInfo) => {
  const resources = trackResources(page)
  const errors: string[] = []
  page.on('pageerror', (error) => errors.push(error.message))
  const sourcePath = fileURLToPath(new URL('../fixtures/exchange/exchange-synthetic-sheets.xlsx', import.meta.url))
  const source = await readFile(sourcePath)
  await page.goto('/')
  await selectOfficeFile(page, sourcePath)
  await expect(page.getByRole('button', { name: '重命名当前文件', exact: true })).toHaveText('exchange-synthetic-sheets.xlsx')
  await expect(page.getByRole('tab', { name: 'Synthetic Data', exact: true })).toHaveAttribute('aria-selected', 'true')
  const address = page.getByRole('textbox', { name: '名称框', exact: true })
  const formula = page.getByRole('textbox', { name: '公式编辑', exact: true })
  await address.fill('A2')
  await address.press('Enter')
  await expect(formula).toHaveValue('Amber Widget')
  const importDiagnostics = await diagnostics(page)
  const marker = '生产表格回环验证'
  await formula.fill(marker)
  // Save must commit the live formula-bar session without a prior Enter or blur.
  const downloaded = await saveDownload(page)
  expect(downloaded.name).toMatch(/\.xlsx$/iu)
  const sheet = officePart(downloaded.bytes, 'xl/worksheets/sheet1.xml')
  const strings = (() => { try { return officePart(downloaded.bytes, 'xl/sharedStrings.xml') } catch { return '' } })()
  expect(`${sheet}${strings}`).toContain(marker)
  expect(sheet).toContain('B2*C2')
  expect(officePart(downloaded.bytes, 'xl/workbook.xml')).toContain('Synthetic Data')
  await selectOfficeFile(page, { name: downloaded.name, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: downloaded.bytes })
  await expect(page.locator('.workspace-task-strip')).toBeHidden()
  await address.fill('A2')
  await address.press('Enter')
  await expect(formula).toHaveValue(marker)
  await address.fill('D2')
  await address.press('Enter')
  await expect(formula).toHaveValue('=B2*C2')
  expectRealParserAndWriter(resources)
  expect(errors).toEqual([])
  await attachEvidence(testInfo, { format: 'XLSX', sourceSha256: createHash('sha256').update(source).digest('hex'), downloadSha256: createHash('sha256').update(downloaded.bytes).digest('hex'), downloadedBytes: downloaded.bytes.length, importDiagnostics, reimportDiagnostics: await diagnostics(page), resources, verifiedCells: { A2: marker, D2: '=B2*C2' }, independentReader: 'Node ZIP/DEFLATE XML inspection; full Office application fidelity remains unverified' })
})

test('production binary DOC imports through the chooser and survives editing into DOCX', async ({ page }, testInfo) => {
  const resources = trackResources(page), errors: string[] = []
  page.on('pageerror', error => errors.push(error.message))
  const sourcePath = fileURLToPath(new URL('../fixtures/legacy/poi-simple.doc', import.meta.url))
  const source = await readFile(sourcePath)
  expect(source.subarray(0, 8).toString('hex')).toBe('d0cf11e0a1b11ae1')
  await page.goto('/')
  await selectOfficeFile(page, sourcePath)
  await expect(page.getByRole('button', { name: '重命名当前文件', exact: true })).toHaveText('poi-simple.doc')
  await expect.poll(() => copyDocumentText(page)).toContain('This is a simple file created with Word 97-SR2.')
  const bridge = page.getByRole('textbox', { name: '文档文字输入', exact: true }), marker = '旧版文档读取回环-'
  await bridge.focus(); await bridge.press('Control+Home'); await bridge.pressSequentially(marker)
  const downloaded = await saveDownload(page)
  expect(downloaded.name).toMatch(/\.docx$/iu)
  expect(officePart(downloaded.bytes, 'word/document.xml').replace(/<[^>]*>/gu, '')).toContain(marker)
  await selectOfficeFile(page, { name: downloaded.name, mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: downloaded.bytes })
  await expect.poll(() => copyDocumentText(page)).toContain(marker)
  expect(await copyDocumentText(page)).toContain('Word 97-SR2.')
  expectRealParserAndWriter(resources); expect(errors).toEqual([])
  await attachEvidence(testInfo, { format: 'DOC → DOCX', sourceSha256: createHash('sha256').update(source).digest('hex'), downloadedBytes: downloaded.bytes.length, resources })
})

test('production binary XLS imports real BIFF cells and preserves edits when saved as XLSX', async ({ page }, testInfo) => {
  const resources = trackResources(page), errors: string[] = []
  page.on('pageerror', error => errors.push(error.message))
  const sourcePath = fileURLToPath(new URL('../fixtures/legacy/poi-Simple.xls', import.meta.url))
  const source = await readFile(sourcePath)
  expect(source.subarray(0, 8).toString('hex')).toBe('d0cf11e0a1b11ae1')
  await page.goto('/')
  await selectOfficeFile(page, sourcePath)
  await expect(page.getByRole('button', { name: '重命名当前文件', exact: true })).toHaveText('poi-Simple.xls')
  const address = page.getByRole('textbox', { name: '名称框', exact: true }), formula = page.getByRole('textbox', { name: '公式编辑', exact: true })
  await address.fill('A1'); await address.press('Enter')
  await expect(formula).toHaveValue('replaceMe')
  const marker = '旧版表格读取回环'
  await formula.fill(marker)
  const downloaded = await saveDownload(page)
  expect(downloaded.name).toMatch(/\.xlsx$/iu)
  expect(officePart(downloaded.bytes, 'xl/workbook.xml')).toContain('Sheet1')
  await selectOfficeFile(page, { name: downloaded.name, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: downloaded.bytes })
  await expect(page.locator('.workspace-task-strip')).toBeHidden()
  await address.fill('A1'); await address.press('Enter'); await expect(formula).toHaveValue(marker)
  expectRealParserAndWriter(resources); expect(errors).toEqual([])
  await attachEvidence(testInfo, { format: 'XLS → XLSX', sourceSha256: createHash('sha256').update(source).digest('hex'), downloadedBytes: downloaded.bytes.length, resources })
})

test('production computation assets initialize real Rust WASM in a browser worker', async ({ page }, testInfo) => {
  const resources = trackResources(page)
  await page.goto('/')
  const context = wasmTaskFixture('aggregate', 'production-aggregate')
  const result = await page.evaluate(async (context) => {
    const code = `self.onmessage = async ({ data }) => {
      try {
        const module = await import(data.moduleURL);
        await module.default();
        if (module.compute_protocol_version() !== 2) throw new Error('Compute WASM protocol mismatch');
        const aggregate = module.create_numeric_aggregate(new Float64Array([4, 7, 9]), new Uint8Array([1, 1, 1]), data.context);
        try {
          while (!aggregate.step(2)) await module.compute_yield();
          self.postMessage({ version: module.compute_version(), ...aggregate.result() });
        } finally { aggregate.free(); }
      } catch (error) { self.postMessage({ error: String(error) }); }
    }`
    const url = URL.createObjectURL(new Blob([code], { type: 'text/javascript' }))
    const worker = new Worker(url, { type: 'module' })
    try {
      return await new Promise<{ version?: string; statistics?: NumericStatistics; context?: typeof context; error?: string }>((resolve, reject) => {
        const timeout = window.setTimeout(() => reject(new Error('Production compute worker timed out')), 20_000)
        worker.onmessage = ({ data }) => { window.clearTimeout(timeout); resolve(data) }
        worker.onerror = (event) => { window.clearTimeout(timeout); reject(new Error(event.message)) }
        worker.postMessage({ moduleURL: new URL('/compute/office_compute.js', location.origin).href, context })
      })
    } finally { worker.terminate(); URL.revokeObjectURL(url) }
  }, context)
  expect(result.error).toBeUndefined()
  expect(result.version).toMatch(/^\d+\.\d+\.\d+/u)
  expect(result.context).toEqual(context)
  expect(result.statistics?.numericCount).toBe(3)
  expect(result.statistics?.sum).toBe(20)
  for (const path of ['/compute/office_compute.js', '/compute/office_compute_bg.wasm']) expect(resources.some((resource) => resource.path === path && resource.status === 200), path).toBe(true)
  await attachEvidence(testInfo, { runtime: 'production preview / dedicated Worker / real public Rust WASM', result, resources, limitation: 'Confirms artifact serving and execution; does not measure large-file performance or prove every product computation uses this module.' })
})

for (const fixture of [
  { path: '../fixtures/exchange/exchange-synthetic-docs.docx', kind: 'document', mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
  { path: '../fixtures/exchange/exchange-synthetic-sheets.xlsx', kind: 'workbook', mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
  { path: '../fixtures/legacy/poi-simple.doc', kind: 'document', mime: 'application/msword' },
  { path: '../fixtures/legacy/poi-simple.xls', kind: 'workbook', mime: 'application/vnd.ms-excel' },
] as const) {
  const sourcePath = fileURLToPath(new URL(fixture.path, import.meta.url))
  const fileName = sourcePath.split(/[\\/]/u).at(-1)!
  test(`production rejects truncated ${fileName}, retains unsaved edits and imports again`, async ({ page }, testInfo) => {
    const errors: string[] = []
    page.on('pageerror', error => errors.push(error.message))
    const source = await readFile(sourcePath)
    await page.goto('/')
    await selectOfficeFile(page, sourcePath)
    const title = page.getByRole('button', { name: '重命名当前文件', exact: true })
    await expect(title).toHaveText(fileName)
    await expect(page.locator('.workspace-task-strip')).toBeHidden()
    const formula = page.getByRole('textbox', { name: '公式编辑', exact: true })
    const original = fixture.kind === 'document' ? await copyDocumentText(page) : await formula.inputValue()
    const marker = '读取失败保留编辑-'
    if (fixture.kind === 'document') {
      const bridge = page.getByRole('textbox', { name: '文档文字输入', exact: true })
      await bridge.focus(); await bridge.press('Control+Home'); await bridge.pressSequentially(marker)
      await expect.poll(() => copyDocumentText(page)).toContain(marker)
    } else {
      await formula.fill(marker)
      await page.getByRole('button', { name: '确认编辑', exact: true }).click()
    }
    const edited = fixture.kind === 'document' ? await copyDocumentText(page) : await formula.inputValue()
    expect(edited).toContain(marker)
    // Retain the real ZIP/OLE magic but remove the required directory and streams.
    const truncated = source.subarray(0, 64)
    await selectOfficeFile(page, { name: `truncated-${fileName}`, mimeType: fixture.mime, buffer: truncated })
    await expect(page.locator('.parser-error')).toBeVisible()
    await expect(page.locator('.workspace-task-strip')).toBeHidden()
    await expect(title).toHaveText(fileName)
    if (fixture.kind === 'document') expect(await copyDocumentText(page)).toBe(edited)
    else await expect(formula).toHaveValue(edited)
    await page.getByRole('button', { name: '关闭错误提示', exact: true }).click()
    await expect(page.locator('.parser-error')).toHaveCount(0)
    await selectOfficeFile(page, sourcePath)
    await expect(page.locator('.workspace-task-strip')).toBeHidden()
    await expect(page.locator('.parser-error')).toHaveCount(0)
    if (fixture.kind === 'document') await expect.poll(() => copyDocumentText(page)).toBe(original)
    else await expect(formula).toHaveValue(original)
    expect(errors).toEqual([])
    await attachEvidence(testInfo, { format: fileName, corruptBytes: truncated.length,
      sourceSha256: createHash('sha256').update(source).digest('hex'),
      preservesUnsavedEdits: true, subsequentImportSucceeds: true })
  })
}
