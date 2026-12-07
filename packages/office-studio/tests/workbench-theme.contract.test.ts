import { expect, test } from 'vitest'
import { createPinia } from 'pinia'
import { theme } from 'antdv-next'
import { defaultWorkbenchTheme, normalizeWorkbenchTheme, workbenchThemeForAccent } from '../src/platform/workbench-theme-model'
import { WorkbenchThemeService } from '../src/platform/workbench-theme-service'
import { workbenchAntTheme } from '../src/platform/workbench-theme'
import { interactionTint } from '../src/rendering/interaction-colors'
import { workbenchThemeColorTokens } from '../src/platform/workbench-theme-colors'
import { resolveChartChordColor } from '../src/features/charts/chart-chord-color'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout'
import { createSpreadsheetScene } from '../src/rendering/spreadsheet/scene'

test('full public palettes are copied and invalid updates do not replace the active theme', () => {
  const service = new WorkbenchThemeService(createPinia()), custom = defaultWorkbenchTheme()
  custom.primary[600] = '#123456'; custom.gray[0] = '#fff8ee'; custom['loop-color'][1] = 'blue.500'
  custom.highlight.background[1] = { color: 'orange.400', alpha: 0.7 }
  service.setTheme(custom)
  custom.gray[0] = '#000000'
  const read = service.getCurrentTheme()
  expect(read.gray[0]).toBe('#fff8ee')
  read.highlight.background[1]!.alpha = 0.1
  expect(service.getCurrentTheme().highlight.background[1]!.alpha).toBe(0.7)
  const malformed = service.getCurrentTheme(); malformed.highlight.background[1]!.alpha = 2
  expect(() => service.setTheme(malformed)).toThrow(RangeError)
  expect(service.getCurrentTheme().primary[600]).toBe('#123456')
  expect(() => normalizeWorkbenchTheme({ primary: {} })).toThrow(TypeError)
  expect(Object.isFrozen(service.currentTheme.value.gray)).toBe(true)
  service.dispose()
})

test('Ant derives live light and dark controls from custom neutral and semantic palettes', () => {
  const value = defaultWorkbenchTheme()
  value.gray[0] = '#fff8ee'; value.gray[50] = '#f7edde'; value.gray[700] = '#362e25'; value.gray[800] = '#29221b'
  value.gray[900] = '#201c18'; value.primary[50] = '#f4ecff'; value.primary[600] = '#6d28d9'; value.jiqing[600] = '#006f73'
  const light = theme.getDesignToken(workbenchAntTheme(value, false)), dark = theme.getDesignToken(workbenchAntTheme(value, true))
  expect(light.colorBgContainer).toBe('#fff8ee'); expect(light.colorBgLayout).toBe('#f7edde')
  expect(light.colorPrimary).toBe('#6d28d9'); expect(light.colorPrimaryBg).toBe('#f4ecff')
  expect(light.cyan).toBe('#006f73'); expect(dark.colorBgContainer).toBe('#29221b')
  expect(dark.colorBgElevated).toBe('#362e25'); expect(dark.colorText).toBe('#f7edde')
  expect(dark.colorPrimaryHover).not.toBe(light.colorPrimaryHover)
})

test('preset changes preserve custom non-primary palettes and independent runtime lifecycles', () => {
  const a = new WorkbenchThemeService(createPinia()), b = new WorkbenchThemeService(createPinia())
  const custom = a.getCurrentTheme(); custom.gray[0] = '#fff8ee'
  a.setTheme(custom); a.setAccent('purple'); a.toggleDarkMode(true)
  expect(a.getCurrentTheme().gray[0]).toBe('#fff8ee'); expect(b.isDarkMode()).toBe(false)
  expect(b.getCurrentTheme().gray[0]).toBe('#FFFFFF')
  expect(workbenchThemeForAccent('green', custom).primary[600]).not.toBe(custom.primary[600])
  a.dispose(); a.dispose()
  expect(() => a.setTheme(custom)).toThrow('已释放'); expect(() => a.toggleDarkMode(false)).toThrow('已释放')
  b.toggleDarkMode(true); expect(b.isDarkMode()).toBe(true); b.dispose()
})

test('authored chart tokens resolve the current loop and highlight palette without being rewritten', () => {
  const custom = defaultWorkbenchTheme()
  custom.purple[400] = '#123456'; custom['loop-color'][1] = 'purple.400'
  custom.highlight.background[1] = { color: 'purple.400', alpha: 0.7 }
  const tokens = workbenchThemeColorTokens(custom)
  expect(tokens['loop-color.1']).toBe('#123456')
  expect(tokens['highlight.background.1']).toBe('rgba(18, 52, 86, 0.7)')
  expect(resolveChartChordColor('loop-color.1', { tokenColors: tokens })).toBe('#123456')
  expect(resolveChartChordColor('highlight.background.1', { tokenColors: tokens })).toBe('rgba(18, 52, 86, 0.7)')
  expect(custom['loop-color'][1]).toBe('purple.400')
  expect(Object.isFrozen(tokens)).toBe(true)
})

test('Canvas selection, fill preview and headers consume host theme without changing authored cells', () => {
  const source = { id: 'sheet', name: 'Sheet', rowCount: 20, columnCount: 10, rowHeights: {}, columnWidths: {},
    cells: { A1: { value: 'author', rawValue: 'author', color: '#8b4513', background: '#ffffdd' } },
    merges: [], freeze: { rows: 1, columns: 1 }, showGridlines: true }
  const before = JSON.stringify(source), primary = '#6d28d9', fill = interactionTint(primary, 0.09)
  const scene = createSpreadsheetScene(new SpreadsheetGeometry(source), { width: 600, height: 360, zoom: 1, scrollLeft: 0, scrollTop: 0 }, {
    activeCell: 'A1', selectedCells: ['A1'], selectedRanges: [{ startRow: 0, endRow: 1, startColumn: 0, endColumn: 0 }],
    fillPreviewRange: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 0 },
    interactionTheme: { primary, selectionFill: fill, headerBackground: '#f7edde', headerActiveBackground: '#f4ecff', headerText: '#654321', frozen: '#996633' },
  })
  expect(scene.commands.some(command => command.kind === 'rect' && command.stroke === primary && command.strokeWidth === 1)).toBe(true)
  expect(scene.commands.some(command => command.kind === 'rect' && command.fill === fill)).toBe(true)
  expect(scene.commands.some(command => command.kind === 'rect' && command.fill === '#f7edde')).toBe(true)
  expect(scene.commands.some(command => command.kind === 'text' && command.text === 'author' && command.color === '#8b4513')).toBe(true)
  expect(scene.commands.some(command => command.kind === 'rect' && command.fill === '#ffffdd')).toBe(true)
  expect(JSON.stringify(source)).toBe(before)
})
