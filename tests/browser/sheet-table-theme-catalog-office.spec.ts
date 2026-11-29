import { expect, test } from '@playwright/test'

// Deferred real Worker/WASM contracts; rebuild matching artifacts in the
// unified validation pass before starting this fixture.
type Theme = { name: string; headerRowStyle: { fill: string }; metadata?: unknown }
interface Snapshot {
  styles?: Record<string, unknown>
  rangeThemes: Record<string, Theme>
  nativeTableThemes: Record<string, { styleXml: string; differentialFormatsXml: string[] }>
  tables: Array<{ id: string; name: string; styleName: string; range: { startRow: number; endRow: number; startCol: number; endCol: number }; showTotalsRow: boolean; showColumnStripes?: boolean; totalsRowSource?: { columns: Record<string, unknown> };
    showFirstColumn?: boolean; styleDefinition?: Theme; nativeStyleSource?: unknown; meta?: Record<string, unknown>;
    columns: Array<{ totalsRowFormulaIsArray?: boolean; totalsRowFormula?: string }> }>
  sheets: Array<{ cells: Record<string, { value: unknown; formula: string | null; metadata?: { nativeFormula?: { type: string; formula: string } } }> }>
}
interface Boundary { boundary: { outputCopies: number } }
interface Result {
  before: Snapshot; first: Snapshot; edited: Snapshot; after: Snapshot
  firstHeaders: string[]; undoHeaders: string[]; redoHeaders: string[]; historyDelta: number
  write: { metrics: Boundary }; writeAgain: { metrics: Boundary }
  parse: { task: { metrics: { transport: { inputTransfers: number } } } }
}
async function roundtrip(page: import('@playwright/test').Page, empty = false): Promise<Result> {
  await page.goto('/packages/office-studio/tests/fixtures/sheet-table-theme-catalog-office.html')
  await page.waitForFunction(() => 'tableThemeCatalogOffice' in window)
  return page.evaluate(options => (window as unknown as {
    tableThemeCatalogOffice: { roundtrip(options: { empty: boolean }): Promise<Result> }
  }).tableThemeCatalogOffice.roundtrip(options), { empty })
}

test('unused catalog and native styles survive actual XLSX save and reopen without any tables', async ({ page }, testInfo) => {
  const value = await roundtrip(page, true)
  expect(value.first.tables ?? []).toEqual([]); expect(value.after.tables ?? []).toEqual([])
  expect(value.first.rangeThemes).toEqual(value.before.rangeThemes)
  expect(Object.keys(value.first.rangeThemes)).toEqual(['table-custom-10', 'table-custom-2'])
  expect(Object.keys(value.after.rangeThemes)).toEqual(['table-custom-10', 'table-custom-2'])
  expect(value.after.rangeThemes).toEqual(value.before.rangeThemes)
  expect(value.first.nativeTableThemes['table-custom-10'].differentialFormatsXml.join('')).toContain('FF998877')
  expect(value.after.nativeTableThemes).toEqual(value.first.nativeTableThemes)
  expect(value.write.metrics.boundary.outputCopies).toBe(1)
  expect(value.parse.task.metrics.transport.inputTransfers).toBe(1)
  await testInfo.attach('catalog-empty-actual-io.json', { body: Buffer.from(JSON.stringify(value, null, 2)), contentType: 'application/json' })
})

test('shared themes retain binding, history and order through two binary roundtrips while inline sources remain independent', async ({ page }) => {
  const value = await roundtrip(page)
  expect(value.firstHeaders).toEqual(['#112233', '#112233', '#112233'])
  expect(value.undoHeaders).toEqual(value.firstHeaders)
  expect(value.redoHeaders).toEqual(['#AABBCC', '#AABBCC', '#112233'])
  expect(value.historyDelta).toBe(1)
  expect(value.first.tables.slice(0, 2).every(table => !table.styleDefinition && !table.nativeStyleSource)).toBe(true)
  expect(value.after.tables.slice(0, 2).every(table => table.styleName === 'table-custom-10' && !table.styleDefinition && !table.nativeStyleSource)).toBe(true)
  expect(value.after.tables[0].showFirstColumn).toBe(true); expect(value.after.tables[1].showFirstColumn).toBe(false)
  expect(value.after.tables[2].styleDefinition).toEqual(value.before.tables[2].styleDefinition)
  expect(value.after.tables.map(table => table.meta)).toEqual(value.before.tables.map(table => table.meta))
  expect(value.after.rangeThemes).toEqual(value.edited.rangeThemes)
  expect(Object.keys(value.after.rangeThemes)).toEqual(['table-custom-10', 'table-custom-2'])
  expect(value.after.rangeThemes['table-custom-2']).toEqual(value.before.rangeThemes['table-custom-2'])
  expect(value.after.nativeTableThemes).toEqual(value.first.nativeTableThemes)
  expect(value.writeAgain.metrics.boundary.outputCopies).toBe(1)
})

test('real table design moves dependent tables once and retains both native totals-array layers through two XLSX roundtrips', async ({ page }) => {
  await page.goto('/packages/office-studio/tests/fixtures/sheet-table-theme-catalog-office.html')
  await page.waitForFunction(() => 'tableThemeCatalogOffice' in window)
  const value = await page.evaluate(() => (window as unknown as { tableThemeCatalogOffice: { totalsRoundtrip(): Promise<{
    before: Snapshot; shown: Snapshot; undone: Snapshot; redone: Snapshot; first: Snapshot; after: Snapshot; historyDelta: number
  }> } }).tableThemeCatalogOffice.totalsRoundtrip())
  expect(value.historyDelta).toBe(1)
  expect(value.undone.tables.map(table => table.range)).toEqual(value.before.tables.map(table => table.range))
  expect(value.redone.tables.map(table => table.range)).toEqual(value.shown.tables.map(table => table.range))
  expect(value.shown.tables[0].range.endRow).toBe(value.before.tables[0].range.endRow + 1)
  expect(value.shown.tables[1].range.startRow).toBe(value.before.tables[1].range.startRow + 1)
  for (const current of [value.first, value.after]) {
    const table = current.tables.find(table => table.name === 'Orders')!
    expect(table.showTotalsRow).toBe(true); expect(table.showColumnStripes).toBe(true)
    expect(table.columns[1].totalsRowFormulaIsArray).toBe(true)
    expect(table.columns[1].totalsRowFormula).toBe('=SUM(Orders[Amount])')
    const footer = current.sheets[0].cells[`${table.range.endRow}:1`]
    expect(footer.formula).toBe('=SUM(Orders[Amount])')
    expect(footer.metadata?.nativeFormula?.type).toBe('array')
    expect(current.sheets[0].cells[`${table.range.endRow}:0`].value).toBe('Total')
    expect(current.rangeThemes).toEqual(value.before.rangeThemes)
  }
})

test('hidden typed author cells and named/CSE dependencies survive real Worker XLSX saving and become real footer cells after reopening', async ({ page }) => {
  await page.goto('/packages/office-studio/tests/fixtures/sheet-table-theme-catalog-office.html')
  await page.waitForFunction(() => 'tableThemeCatalogOffice' in window)
  const value = await page.evaluate(() => (window as unknown as { tableThemeCatalogOffice: { hiddenTotalsRoundtrip(): Promise<{
    hidden: Snapshot; first: Snapshot; restored: Snapshot; after: Snapshot; style: { fill: string; font: { italic: boolean } }
  }> } }).tableThemeCatalogOffice.hiddenTotalsRoundtrip())
  expect(Object.keys(value.hidden.tables[0].totalsRowSource!.columns)).toHaveLength(2)
  expect(Object.keys(value.first.tables[0].totalsRowSource!.columns)).toHaveLength(2)
  expect(value.style.fill).toBe('#445566'); expect(value.style.font.italic).toBe(true)
  for (const current of [value.restored, value.after]) {
    const table = current.tables.find(table => table.name === 'Orders')!
    expect(table.totalsRowSource).toBeUndefined(); expect(table.showTotalsRow).toBe(true)
    const row = table.range.endRow, cells = current.sheets[0].cells
    expect(cells[`${row}:0`].value).toBe(42)
    expect(cells[`${row}:1`].metadata?.nativeFormula?.type).toBe('array')
    expect(cells[`${row}:1`].metadata?.nativeFormula?.formula).toBe('=SUM(Orders[Amount])')
  }
})

test('real foreign table copy and optional paste preserve one history and independent theme/footer bindings through XLSX', async ({ page }) => {
  await page.goto('/packages/office-studio/tests/fixtures/sheet-table-theme-catalog-office.html')
  await page.waitForFunction(() => 'tableThemeCatalogOffice' in window)
  const value = await page.evaluate(() => (window as unknown as { tableThemeCatalogOffice: { copiedHiddenTotalsRoundtrip(): Promise<{
    all: Snapshot; formats: Snapshot; redonePaste: Snapshot; undone: Snapshot; first: Snapshot; restored: Snapshot; after: Snapshot; style: { fill: string }; historyDelta: number
  }> } }).tableThemeCatalogOffice.copiedHiddenTotalsRoundtrip())
  expect(value.historyDelta).toBe(1); expect(value.formats.tables).toHaveLength(0); expect(value.undone.tables).toHaveLength(0)
  expect(Object.keys(value.formats.rangeThemes)).toEqual(['table-custom-10', 'table-custom-2'])
  expect(Object.keys(value.formats.styles ?? {})).toEqual(['HiddenNamed'])
  expect(value.all.tables).toHaveLength(1); expect(value.redonePaste.tables).toHaveLength(1)
  expect(value.first.tables[0].range.startCol).toBe(4); expect(value.first.tables[0].totalsRowSource).toBeDefined()
  expect(value.style.fill).toBe('#445566')
  for (const current of [value.first, value.after]) {
    const table = current.tables[0]; expect(table.styleName).not.toBe('table-custom-10')
    expect(current.rangeThemes[table.styleName].headerRowStyle.fill).toBe('#112233')
    expect(current.rangeThemes['table-custom-10'].headerRowStyle.fill).toBe('#FFFFFF')
  }
  expect(value.after.sheets[0].cells['4:4'].value).toBe(42)
  expect(value.after.sheets[0].cells['4:5'].metadata?.nativeFormula?.type).toBe('array')
})
