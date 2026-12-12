import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sheetChartPanelWidth } from '../src/features/sheet-workbench/sheet-chart-source.ts'
import { sheetChartPanelLabels } from '../src/i18n/sheets/locales/chart-panel.ts'

test('chart editor starts at setup in each locale and keeps route keys language independent', () => {
  assert.deepEqual(sheetChartPanelLabels().tabs, [{ key: 'data', label: '类型与数据' }, { key: 'style', label: '自定义样式' }])
  assert.equal(sheetChartPanelLabels('zh-TW').title, '編輯圖表')
  assert.deepEqual(sheetChartPanelLabels('unknown').tabs.map(tab => tab.label), ['Setup', 'Customize'])
  assert.deepEqual(sheetChartPanelLabels('ar-SA').tabs.map(tab => tab.key), ['data', 'style'])
})

test('chart panel width follows desktop sidebar limits', () => {
  assert.equal(sheetChartPanelWidth(), 340)
  assert.equal(sheetChartPanelWidth(Number.NaN), 340)
  assert.equal(sheetChartPanelWidth(150), 280)
  assert.equal(sheetChartPanelWidth(551), 551)
  assert.equal(sheetChartPanelWidth(950), 800)
})
