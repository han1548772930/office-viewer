import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createSheetRibbon } from '../src/components/spreadsheet/sheet-ribbon.ts'
import { ribbonInvocation } from '../src/platform/ribbon/ribbon-schema.ts'
import { createRibbonMenuModel, ribbonMenuInvocation } from '../src/platform/ribbon/ribbon-command-menu.ts'
import { crosshairHighlightRanges, sheetCrosshairPalette } from '../src/features/sheet-crosshair/crosshair-highlight.ts'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { createSpreadsheetScene } from '../src/rendering/spreadsheet/scene.ts'

const selected = { startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 }

test('crosshair ranges cover the selected row and column outside the selected cells', () => {
  const ranges = crosshairHighlightRanges([selected], 4, 4)
  assert.equal(ranges.length, 4)
  for (const range of ranges) {
    for (let row = range.startRow; row <= range.endRow; row += 1) {
      for (let column = range.startColumn; column <= range.endColumn; column += 1) {
        assert.ok(row === selected.startRow || column === selected.startColumn)
        assert.ok(!(row === selected.startRow && column === selected.startColumn))
      }
    }
  }
})

test('crosshair combines multiple cell ranges and excludes whole-row or whole-column selections', () => {
  const ranges = crosshairHighlightRanges([
    selected,
    { startRow: 2, endRow: 2, startColumn: 2, endColumn: 2 },
    { startRow: 0, endRow: 0, startColumn: 0, endColumn: 3 },
    { startRow: 0, endRow: 3, startColumn: 3, endColumn: 3 },
  ], 4, 4)
  for (const range of ranges) {
    assert.ok(!(range.startRow === 0 && range.endRow === 0 && range.startColumn === 0 && range.endColumn === 3))
    assert.ok(!(range.startColumn === 3 && range.endColumn === 3 && range.startRow === 0 && range.endRow === 3))
  }
  assert.deepEqual(crosshairHighlightRanges([{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 3 }], 4, 4), [])
  assert.deepEqual(crosshairHighlightRanges([{ startRow: 0, endRow: 3, startColumn: 2, endColumn: 2 }], 4, 4), [])
})

test('crosshair is painted as a view overlay while the selection outline remains visible', () => {
  const geometry = new SpreadsheetGeometry({ id: 'crosshair', name: 'Crosshair', cells: {}, rowCount: 4, columnCount: 4 })
  const viewport = { width: 500, height: 300, scrollLeft: 0, scrollTop: 0, zoom: 1 }
  const scene = createSpreadsheetScene(
    geometry,
    viewport,
    { activeCell: 'B2', selectedCells: [], selectedRanges: [selected], interactionTheme: { primary: '#7b2cbf' }, crosshairHighlight: { enabled: true, color: 'rgba(91, 141, 239, 0.18)' } },
  )
  const highlights = scene.commands.filter(command => command.kind === 'rect' && command.fill === 'rgba(91, 141, 239, 0.18)')
  const rect = geometry.cellRect(1, 1, viewport)
  const center = { x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 }
  assert.ok(highlights.length > 0)
  const outlineIndex = scene.commands.findIndex(command => command.kind === 'rect' && command.stroke === '#7b2cbf' && command.strokeWidth === 2)
  assert.ok(outlineIndex >= 0, 'selection outline follows the configured theme')
  assert.ok(highlights.every(command => scene.commands.indexOf(command) < outlineIndex), 'selection outline remains above crosshair highlights')
  assert.ok(highlights.every(command => center.x < command.x || center.x >= command.x + command.width
    || center.y < command.y || center.y >= command.y + command.height))
})

test('crosshair Ribbon and color menu dispatch operations and reflect the current view state', () => {
  const token = 'highlight.background.9'
  const palette = sheetCrosshairPalette({ purple: '#123456' })
  assert.equal(palette.length, 16)
  assert.equal(palette[0].color, 'rgba(18, 52, 86, 0.3)')
  assert.equal(palette[8].color, 'rgba(18, 52, 86, 0.15)')
  const view = createSheetRibbon({
    canUndo: false, canRedo: false, hasSheet: true, canMerge: false, canUnmerge: false,
    canDeleteRow: true, canDeleteColumn: true, chartAvailable: true, dataValidationAvailable: true,
    canSort: true, fontFamily: 'Aptos', fontSize: 11, numberFormat: 'general',
    gridlines: true, frozen: false, zoom: 100, fullscreen: false, crosshairEnabled: true, crosshairToken: token, crosshairPalette: palette,
  }).find(tab => tab.id === 'view')
  const item = view.groups[0].items.find(item => item.id === 'sheet.operation.toggle-crosshair-highlight')
  assert.equal(item.activated, true)
  assert.deepEqual(ribbonInvocation(item), { commandId: 'sheet.operation.toggle-crosshair-highlight', params: undefined })
  const menu = createRibbonMenuModel(item.children)
  assert.equal(item.children.length, 16)
  assert.deepEqual(menu.selectedKeys, [`sheet.operation.crosshair-color.${token}`])
  assert.deepEqual(ribbonMenuInvocation(menu, `sheet.operation.crosshair-color.${token}`), {
    commandId: 'sheet.operation.set-crosshair-highlight-color', params: { value: token },
  })
})

test('crosshair clips each visible cell once across frozen panes, hidden axes, scrolling and zoom', () => {
  const sheet = { id: 'crosshair-panes', name: 'Crosshair panes', cells: {}, rowCount: 12, columnCount: 12,
    freeze: { rows: 2, columns: 2 }, hiddenRows: [3], hiddenColumns: [3], defaultRowHeight: 26, defaultColumnWidth: 80 }
  const before = structuredClone(sheet)
  const geometry = new SpreadsheetGeometry(sheet)
  const viewport = { width: 580, height: 340, scrollLeft: 135, scrollTop: 52, zoom: 1.25 }
  const selections = [selected, { startRow: 4, endRow: 4, startColumn: 4, endColumn: 4 }]
  const color = 'rgba(141, 99, 201, 0.16)'
  const scene = createSpreadsheetScene(geometry, viewport, {
    activeCell: 'E5', selectedCells: [], selectedRanges: selections, crosshairHighlight: { enabled: true, color },
  })
  const highlights = scene.commands.filter(command => command.kind === 'rect' && command.fill === color)
  const panes = geometry.panes(viewport)
  assert.ok(highlights.length > 0)
  for (const command of highlights) assert.ok(panes.some(pane => JSON.stringify(pane.clip) === JSON.stringify(command.clip)))
  for (const pane of panes) {
    for (const row of pane.rows) {
      for (const column of pane.columns) {
        const rect = geometry.cellRect(row, column, viewport, false)
        const x = rect.x + rect.width / 2, y = rect.y + rect.height / 2
        if (x < pane.clip.x || x >= pane.clip.x + pane.clip.width || y < pane.clip.y || y >= pane.clip.y + pane.clip.height) continue
        const selectedCell = selections.some(range => row === range.startRow && column === range.startColumn)
        const expected = !selectedCell && selections.some(range => row === range.startRow || column === range.startColumn)
        const painted = highlights.filter(command => x >= command.x && x < command.x + command.width
          && y >= command.y && y < command.y + command.height && x >= command.clip.x && x < command.clip.x + command.clip.width
          && y >= command.clip.y && y < command.clip.y + command.clip.height)
        assert.equal(painted.length, expected ? 1 : 0, `cell ${row}:${column}`)
      }
    }
  }
  assert.deepEqual(sheet, before)
  const disabled = createSpreadsheetScene(geometry, viewport, {
    activeCell: 'E5', selectedCells: [], selectedRanges: selections, crosshairHighlight: { enabled: false, color },
  })
  assert.ok(!disabled.commands.some(command => command.kind === 'rect' && command.fill === color))
})


test('formula references replace normal crosshair input without replacing the edited-cell selection', () => {
  const geometry = new SpreadsheetGeometry({ id: 'ref', name: 'Ref', cells: {}, rowCount: 6, columnCount: 6, freeze: { rows: 1, columns: 1 } })
  const viewport = { width: 880, height: 320, scrollLeft: 0, scrollTop: 0, zoom: 1.25 }
  const highlight = '#ce157b', outline = '#128f44'
  const draw = formulaReferenceRanges => createSpreadsheetScene(geometry, viewport, {
    activeCell: 'B2', editing: true, selectedCells: [], selectedRanges: [selected], formulaReferenceRanges,
    formulaReferenceColor: outline, crosshairHighlight: { enabled: true, color: highlight },
  }).commands
  const normal = draw(undefined), blank = draw([]), picked = draw([{ startRow: 3, endRow: 4, startColumn: 3, endColumn: 3 }])
  const overlays = commands => commands.filter(command => command.kind === 'rect' && command.fill === highlight)
  const covers = (commands, row, column) => {
    const rect = geometry.cellRect(row, column, viewport)
    return overlays(commands).some(command => rect.x + rect.width / 2 > command.x && rect.x + rect.width / 2 < command.x + command.width
      && rect.y + rect.height / 2 > command.y && rect.y + rect.height / 2 < command.y + command.height)
  }
  assert.equal(overlays(blank).length, 0)
  assert.equal(covers(normal, 1, 0), true)
  assert.equal(covers(picked, 1, 0), false)
  assert.equal(covers(picked, 4, 0), true)
  assert.ok(picked.some(command => command.kind === 'rect' && command.stroke === outline && command.clip && command.pixelSnap))
  assert.deepEqual(overlays(draw([{ ...selected, rangeType: 1 }])), [])
})

test('crosshair resolves named highlight paths before control colors and honors both opacity rows independently', async () => {
  const { workbenchThemeColorTokens } = await import('../src/platform/workbench-theme-colors.ts')
  const { defaultWorkbenchTheme } = await import('../src/platform/workbench-theme-model.ts')
  const first = defaultWorkbenchTheme(), second = defaultWorkbenchTheme()
  first.highlight.background[1] = { color: 'purple.500', alpha: 0.42 }
  first.highlight.background[9] = { color: '#1e1f20', alpha: 0 }
  first.purple[500] = '#112233'
  const a = sheetCrosshairPalette({ purple: '#ffffff' }, workbenchThemeColorTokens(first))
  assert.equal(a[0].color, 'rgba(17, 34, 51, 0.42)')
  assert.equal(a[8].color, 'rgba(30, 31, 32, 0)')
  assert.equal(sheetCrosshairPalette({}, workbenchThemeColorTokens(second))[0].color, 'rgba(144, 97, 249, 0.3)')
  assert.deepEqual(sheetCrosshairPalette(), sheetCrosshairPalette({}, workbenchThemeColorTokens(second)))
})

test('frozen nonzero origins and hidden axes clip the theme tint to the four panes, excluding the merged selection', () => {
  const geometry = new SpreadsheetGeometry({ id: 'merged', name: 'Merged', rowCount: 40, columnCount: 30, cells: {},
    defaultColumnWidth: 62, defaultRowHeight: 24, freeze: { rows: 2, columns: 2, firstRow: 2, firstColumn: 2 },
    hiddenRows: [6], hiddenColumns: [5], merges: ['D4:E5'] })
  const viewport = { width: 700, height: 400, scrollLeft: 11, scrollTop: 7, zoom: 1.25 }
  const color = 'rgba(17, 34, 51, 0.42)'
  const scene = createSpreadsheetScene(geometry, viewport, { activeCell: 'D4', selectedCells: [],
    crosshairHighlight: { enabled: true, color } })
  const fills = scene.commands.filter(command => command.kind === 'rect' && command.fill === color)
  assert.ok(fills.length)
  for (const pane of geometry.panes(viewport)) {
    for (const row of pane.rows) for (const column of pane.columns) {
      const cell = geometry.cellRect(row, column, viewport, false)
      const x = cell.x + cell.width / 2, y = cell.y + cell.height / 2
      const inside = box => x >= box.x && y >= box.y && x < box.x + box.width && y < box.y + box.height
      if (!cell.width || !cell.height || !inside(pane.clip)) continue
      const inRow = row === 3 || row === 4, inColumn = column === 3 || column === 4
      assert.equal(fills.filter(item => inside(item) && inside(item.clip)).length, Number(inRow !== inColumn), `${row}:${column}`)
    }
  }
})
