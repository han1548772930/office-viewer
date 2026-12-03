import { expect, test, type Locator, type Page } from '@playwright/test'

// Shared navigation for statistical-type drafts. Importing this helper runs nothing.
export async function bootStatisticalWorkbench(page: Page) {
  await page.setViewportSize({ width: 1440, height: 900 })
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布' })).toBeVisible()
}

export function chartSettingsPanel(page: Page, editor: Locator, header: string) {
  return editor.locator('.ant-collapse-item').filter({ has: page.getByText(header, { exact: true }) }).last()
}
export async function openStatisticalSettings(page: Page, title: string) {
  const editor = await openRenderedChartSettings(page, page.getByRole('button', { name: title, exact: true }))
  await expect(editor.getByText('正在读取图表数据源…', { exact: true })).toHaveCount(0)
  return editor
}
export async function openRenderedChartSettings(page: Page, chart: Locator) {
  await chart.scrollIntoViewIfNeeded()
  const entry = await chart.evaluate(element => {
    const bounds = element.getBoundingClientRect(), overlay = element.closest('.chart-overlay')
    if (!overlay) throw new Error('Rendered chart has no overlay host')
    const host = overlay.getBoundingClientRect(), clip = getComputedStyle(overlay).clipPath.match(/^inset\(([^)]+)\)$/)
    if (!clip) throw new Error('Rendered chart has no rectangular viewport clip')
    const insets = clip[1].split(/\s+/).map(value => Number.parseFloat(value))
    if (insets.length !== 4 || insets.some(value => !Number.isFinite(value))) throw new Error('Rendered chart viewport clip is unavailable')
    const left = Math.max(bounds.left, host.left + insets[3]), top = Math.max(bounds.top, host.top + insets[0]),
      right = Math.min(bounds.right, host.right - insets[1]), bottom = Math.min(bounds.bottom, host.bottom - insets[2])
    if (right <= left || bottom <= top) throw new Error('Rendered chart has no visible click area')
    // The default (0, 0) author position starts beneath the sheet headers.
    // Select its visible background with an ordinary, hit-tested click.
    return { position: { x: left - bounds.left + Math.min(4, (right - left) / 2), y: top - bounds.top + Math.min(4, (bottom - top) / 2) },
      chart: bounds.toJSON(), overlay: host.toJSON(), clip: getComputedStyle(overlay).clipPath, visible: { left, top, right, bottom } }
  })
  await chart.click({ position: entry.position })
  const chartId = await chart.getAttribute('data-chart-id')
  if (!chartId) throw new Error('Rendered chart has no content identity')
  const menu = page.locator(`[data-chart-menu-id="${chartId}"]`).getByRole('button', { name: '图表菜单', exact: true })
  await expect(menu).toBeVisible()
  await test.info().attach('chart-settings-entry-geometry', { body: JSON.stringify({ ...entry, menu: await menu.boundingBox() }), contentType: 'application/json' })
  await menu.click()
  await page.getByRole('menuitem', { name: /^编辑图表(?:\s+F2)?$/ }).click()
  const editor = page.getByRole('dialog', { name: '图表设置', exact: true })
  await expect(editor).toBeVisible()
  return editor
}
export async function openStatisticalTypePanel(page: Page, editor: Locator) {
  await selectChartSettingsTab(editor, '样式')
  await editor.getByText('图型专属设置', { exact: true }).click()
  return chartSettingsPanel(page, editor, '图型专属设置')
}
export async function selectChartSettingsTab(editor: Locator, tab: '样式' | '数据') {
  const target = editor.getByRole('tab', { name: tab, exact: true })
  if (await target.count()) { await target.click(); await expect(target).toHaveAttribute('aria-selected', 'true') }
}
export async function openStatisticalDataPanel(page: Page, editor: Locator) {
  await selectChartSettingsTab(editor, '数据')
  return chartSettingsPanel(page, editor, '数据源与字段')
}
export async function changeChartNumber(panel: Locator, label: string, value: string) {
  const field = panel.getByRole('spinbutton', { name: label, exact: true })
  await field.fill(value); await field.press('Tab')
}
export async function chooseChartValue(page: Page, panel: Locator, label: string, value: string) {
  const control = panel.getByRole('combobox', { name: label, exact: true })
  if (await control.getAttribute('aria-expanded') !== 'true') await control.click()
  const dropdown = await chartSelectDropdown(page, control)
  const option = dropdown.getByText(chartFieldLabel(value))
  // Keyboard navigation scrolls Ant's virtual list without changing the draft.
  for (let step = 0; step < 128 && await option.count() === 0; step++) await control.press('ArrowDown')
  await option.click()
}
export async function chartSelectDropdown(page: Page, control: Locator) {
  const listId = await control.getAttribute('aria-controls')
  const dropdowns = page.locator('.ant-select-dropdown:visible')
  const dropdown = listId ? dropdowns.filter({ has: page.locator(`[id="${listId}"]`) }) : dropdowns.last()
  await expect(dropdown).toBeVisible()
  return dropdown
}
export function chartFieldLabel(value: string) {
  // A refreshed source includes its cell address in the label. Match the same
  // field name before and after refresh without allowing substring matches.
  const escaped = value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  return new RegExp(`^(?:[A-Z]+[1-9]\\d* · )?${escaped}$`)
}
export function selectedChartValue(page: Page, panel: Locator, label: string) {
  return panel.locator('.ant-form-item').filter({ has: page.getByRole('combobox', { name: label, exact: true }) })
    .last().locator('.ant-select-content-has-value')
}
export async function applyStatisticalSettings(editor: Locator) {
  await editor.getByRole('button', { name: '应用', exact: true }).click()
  const close = editor.getByRole('button', { name: '关闭', exact: true }).last()
  await expect(close).toBeEnabled(); await expect(editor).toBeVisible()
  await close.click(); await expect(editor).toBeHidden()
}

export async function statisticalChartSnapshot(page: Page, reopen = false) {
  return page.evaluate(async createCopy => {
    const resource = performance.getEntriesByType('resource').find(entry => /\/src\/runtime\.ts(?:\?|$)/.test(entry.name))!
    const { officeAPI } = await import(resource.name), current = officeAPI.getActiveWorkbook()!
    const workbook = createCopy ? officeAPI.createWorkbook({ ...current.save(), id: crypto.randomUUID() }, { makeCurrent: false }) : current
    try {
      const chart = workbook.getActiveSheet()!.getCharts()[0]!, info = chart.getInfo()
      const [raw, layout, commands] = await Promise.all([chart.getComputedData(), chart.getComputedLayout(), chart.getComputedRenderCommands()])
      return { contents: JSON.stringify(workbook.save()), revision: info.revision, legend: info.legend, valueFields: info.valueFields,
        options: JSON.parse(JSON.stringify(chart.getOptions())), raw: JSON.parse(JSON.stringify(raw)), layout, paint: JSON.stringify(commands) }
    } finally {
      if (createCopy) officeAPI.disposeUnit(workbook.getId())
    }
  }, reopen)
}
export async function statisticalChartHistory(page: Page, action: 'undo' | 'redo') {
  await page.evaluate(async operation => {
    const resource = performance.getEntriesByType('resource').find(entry => /\/src\/runtime\.ts(?:\?|$)/.test(entry.name))!
    const { officeAPI } = await import(resource.name), workbook = officeAPI.getActiveWorkbook()!
    if (operation === 'undo') workbook.undo(); else workbook.redo()
  }, action)
}

export interface StatisticalDrawCommand {
  kind: string
  fill?: string
  stroke?: string
  color?: string
  width?: number
  height?: number
  x1?: number
  x2?: number
  y1?: number
  y2?: number
}
export const statisticalPaint = (paint: string): StatisticalDrawCommand[] => JSON.parse(paint)
