import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { computed, createApp, h, ref } from 'vue'
import { ConfigProvider, theme } from 'antdv-next'
import { OfficeStudio } from '../../src/api/office-studio'
import { FOffice } from '../../src/api/facade'
import { SHEET_SHAPE_COMMANDS } from '../../src/api/sheet-shape-commands'
import ExcelWorkbench from '../../src/components/ExcelWorkbench.vue'
import { createBlankWorkbook, createCell, defaultCellStyle } from '../../src/domain/model'
import { applyExcelWorkbookView, parseCellKey, toExcelWorkbookView } from '../../src/services/excelViewAdapter'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout'
import { createSpreadsheetScene } from '../../src/rendering/spreadsheet/scene'
import { createWorkspaceUnitKey } from '../../../../examples/workbench/src/workspace-unit-key'
import { sheetDrawingWorkbook } from './sheet-drawing-model-fixture.js'
const copy = value => JSON.parse(JSON.stringify(value))
const initial = createBlankWorkbook(), sheet = initial.sheets[0]
initial.id = 'painter-browser'; initial.name = '格式刷'; initial.calculationMode = 'manual'; initial.activeSheetId = sheet.id = 'painter-main'
sheet.rowCount = 200; sheet.columnCount = 26; sheet.defaultColumnWidth = 90; sheet.defaultRowHeight = 26
sheet.cells['0:0'] = createCell(0, 0, 123.456)
sheet.cells['0:0'].style = { ...defaultCellStyle(), font: { family: 'Courier New', size: 18, bold: true, italic: true, underline: true, strike: false, color: '#123456' }, fill: '#abcdef', horizontal: 'right', vertical: 'bottom', wrap: true, wrapStrategy: 'wrap', numberFormat: '0.00', border: { bottom: { style: 'double', color: '#336699' } }, rotation: 45, rotationVertical: false, shrinkToFit: true, indent: 2, metadata: { vendor: { id: 'source-style' } } }
sheet.cells['0:1'] = createCell(0, 1, 'source B1'); sheet.cells['0:1'].style.font.italic = true
sheet.cells['1:0'] = createCell(1, 0, 'source A2'); sheet.cells['1:0'].style.fill = '#00ff00'
sheet.cells['1:1'] = createCell(1, 1, 'default source')
sheet.cells['3:3'] = { ...createCell(3, 3, .25), formula: '=1/4', dataType: 'formula', cachedDataType: 'number', display: '0.25', metadata: { target: 'formula' }, hyperlink: 'https://target.test' }
sheet.cells['3:4'] = { ...createCell(3, 4, '00123'), dataType: 'text', richText: [{ text: '00123', style: { italic: true } }], metadata: { target: 'text' } }
sheet.cells['4:3'] = createCell(4, 3, 7); sheet.cells['4:4'] = createCell(4, 4, false); sheet.cells['4:4'].style.font.bold = true
sheet.cells['10:13'] = createCell(10, 13, 'outside')
const second = copy(createBlankWorkbook().sheets[0]); second.id = 'painter-second'; second.name = '第二工作表'; second.rowCount = 200; second.columnCount = 26; second.defaultColumnWidth = 90; second.defaultRowHeight = 26
second.cells['3:3'] = createCell(3, 3, 'second target'); initial.sheets.push(second)
for (const sheet of initial.sheets) for (const cell of Object.values(sheet.cells)) {
  cell.authoredStyle = copy(cell.style)
  cell.dataType ??= cell.formula ? 'formula' : typeof cell.value === 'number' ? 'number' : typeof cell.value === 'boolean' ? 'boolean' : cell.value === null ? 'blank' : 'text'
  cell.cachedDataType ??= null
  cell.hyperlink ??= null
}
Object.assign(initial, applyExcelWorkbookView(initial, toExcelWorkbookView(initial)))
const standalone = new URLSearchParams(location.search).has('standalone'), studio = new OfficeStudio({ workbook: initial }), api = FOffice.newAPI(studio)
// Embedded hosts may retain a component across unit replacement; the example
// workspace deliberately remounts it when its history owner changes. Exercise both.
const retainedHost = new URLSearchParams(location.search).has('retainedHost')
let base = copy(initial), pendingStandaloneView, pointerId = 0
let emitted = 0, disposed = false
const view = ref(standalone ? toExcelWorkbookView(initial) : undefined), dark = ref(false), variant = ref('classic'), workbenchRef = ref(), notices = [], executed = [], requests = [], valueChanges = [], canceled = new Set()
const unitKey = createWorkspaceUnitKey()
const direction = computed(() => studio.regionalSettings.locale.value === 'ar-SA' ? 'rtl' : 'ltr')
studio.events.addEvent('CommandExecuted', event => executed.push(copy(event)))
studio.events.addEvent('SheetValueChanged', event => valueChanges.push(copy(event)))
studio.events.addEvent('SheetFormatPainterConfirmationRequested', event => requests.push(copy(event)))
studio.events.addEvent('BeforeCommandExecute', event => { if (canceled.has(event.id)) event.cancel = true })
const capturePointer = event => { pointerId = event.pointerId }
document.addEventListener('pointerdown', capturePointer, true)
const current = () => {
  if (!standalone) return studio.editor.workbook.model
  if (pendingStandaloneView) {
    base = applyExcelWorkbookView(base, pendingStandaloneView)
    pendingStandaloneView = undefined
  }
  return base
}
const renderedWorkbook = () => standalone ? view.value : workbenchRef.value?.$?.setupState.workbook
const active = () => current().sheets.find(item => item.id === current().activeSheetId) ?? current().sheets[0]
const replace = model => {
  if (!standalone) { studio.editor.workbook.replace(model); return }
  base = model; pendingStandaloneView = undefined; view.value = toExcelWorkbookView(model)
}
// Observe real component wiring through the fixture; no product-only testing API is exported.
function findComponent(vnode, name) {
  if (vnode?.component) {
    if ((vnode.component.type.__name ?? vnode.component.type.name) === name) return vnode.component
    const nested = findComponent(vnode.component.subTree, name)
    if (nested) return nested
  }
  if (Array.isArray(vnode?.children)) for (const child of vnode.children) {
    const nested = findComponent(child, name)
    if (nested) return nested
  }
}
let conditionalReentry
window.painterFixture = {
  load: model => { replace(model); emitted = 0 },
  seedSharedModel: () => {
    const model = sheetDrawingWorkbook(), source = model.sheets[0]
    source.images = []; source.cells['0:3'] = createCell(0, 3, 0)
    source.dataValidations = [{ id: 'checkbox', type: 'checkbox', ranges: [{ startRow: 0, endRow: 0, startCol: 3, endCol: 3 }] }]
    model.charts[0].position = { x: 600, y: 200 }; model.charts[0].size = { width: 450, height: 300 }
    replace(model); emitted = 0
  },
  showDrawingObjects: () => workbenchRef.value.$.setupState.shapeUi.run(SHEET_SHAPE_COMMANDS.objects),
  sharedModel: () => {
    const setup = workbenchRef.value.$.setupState, model = setup.readStandaloneModel()
    const chart = findComponent(workbenchRef.value.$.subTree, 'ChartOverlay')?.setupState.domainWorkbook
    return { chartShared: chart === model, sparklineShared: setup.sparklineSourceHost?.context.formulaWorkbook === model,
      activeSheetId: model.activeSheetId, chartValue: chart?.sheets[0]?.cells['1:1']?.value,
      drawingCount: setup.shapeUi.objects.value.length }
  },
  dispose: () => {
    if (disposed) return
    disposed = true
    app.unmount(); app = undefined; studio.dispose(); conditionalReentry?.dispose(); conditionalReentry = undefined
    document.removeEventListener('pointerdown', capturePointer, true)
    pendingStandaloneView = undefined; view.value = undefined; workbenchRef.value = undefined; base = copy(initial)
    notices.length = executed.length = requests.length = valueChanges.length = 0; canceled.clear()
  },
  snapshot: (id) => copy(id ? studio.getWorkbookModel(id) : current()),
  cell: (key, sheetId) => copy(current().sheets.find(sheet => sheet.id === sheetId)?.cells[key] ?? null),
  revision: () => studio.getWorkbookRevision(current().id),
  state: () => copy(studio.sheetFormatPainter.state), source: () => studio.sheetFormatPainter.getSource(),
  history: (id = studio.activeWorkbookId) => { const unit = studio.editor.history.units[id]; return { undo: unit?.undo.length ?? 0, redo: unit?.redo.length ?? 0, emits: emitted } },
  commands: () => copy(executed), notifications: () => copy(notices), requests: () => copy(requests),
  valueChanges: () => copy(valueChanges),
  conditionalPreview: () => copy(findComponent(workbenchRef.value?.$?.subTree, 'SpreadsheetCanvas')?.props.conditionalFormatPreview ?? []),
  selectionState: () => copy(studio.getSelectionState(current().id, active().id)),
  clearHistory: () => studio.editor.history.clear(current().id),
  reopenSameId: () => { const saved = copy(current()); studio.disposeUnit(saved.id); studio.createWorkbook(saved) },
  reenterConditional: mode => {
    conditionalReentry?.dispose(); conditionalReentry = undefined
    if (!mode) return
    conditionalReentry = studio.events.addEvent('CommandExecuted', event => {
      if (event.id !== 'sheet.command.set-conditional-formats') return
      if (mode === 'content') api.getActiveWorkbook().getActiveSheet().getRange('N11').setValue('listener revision')
      else {
        const previous = studio.activeWorkbookId
        studio.createWorkbook({ ...copy(initial), id: 'painter-reentrant-book' }); studio.activateWorkbook(previous)
      }
    })
  },
  cancel: (id, enabled) => { if (enabled) canceled.add(id); else canceled.delete(id) },
  appearance: (isDark, language = 'zh-CN') => { dark.value = isDark; studio.toggleDarkMode(isDark); studio.regionalSettings.setLocale(language) },
  variant: value => { variant.value = value },
  selections: (ranges, options = {}) => studio.setSelections(current().id, active().id, ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow, startCol: range.startCol ?? range.startColumn, endCol: range.endCol ?? range.endColumn })), options),
  command: (id, ranges, extra = {}) => studio.executeCommandSync(id, { unitId: current().id, sheetId: active().id, ...(ranges ? { ranges } : {}), ...extra }),
  uiPaint(ranges) {
    return workbenchRef.value.$.setupState.finishFormatPainterSelection({ canceled: false, key: 'B6',
      ranges: ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol }))
    })
  },
  setSourceSize: value => api.getActiveWorkbook().getSheetBySheetId('painter-main').getRange('A1').setFontSize(value),
  mutate: () => api.getActiveWorkbook().getSheetBySheetId('painter-main').getRange('N11').setValue('new revision'),
  mutateStandalone: () => { const model = copy(current()); model.sheets[0].cells['10:13'] = createCell(10, 13, 'new standalone revision'); replace(model) },
  mutateStandaloneView: value => { const cell = view.value.sheets[0].cells.N11; cell.value = value; cell.rawValue = value },
  mutateSourceConditional: () => { const model = copy(current()); model.sheets[0].conditionalFormats[0].style.fill = '#3344dd'; replace(model) },
  activateSheet: id => { if (standalone) { current().activeSheetId = id; view.value = toExcelWorkbookView(base) } else api.getActiveWorkbook().setActiveSheet(id) },
  activateWorkbook: id => studio.activateWorkbook(id),
  newWorkbook: () => api.createWorkbook({ ...copy(initial), id: 'painter-other-book' }),
  reopen: model => api.createWorkbook({ ...model, id: 'painter-reopened' }),
  seed: mode => {
    const model = copy(initial), source = model.sheets[0]
    if (mode === 'large-range') source.rowCount = 200_000
    if (mode === 'numeric-bars') source.cells['1:0'] = createCell(1, 0, 0)
    if (mode === 'merged' || mode === 'conditional-merged') source.mergedRanges = [{ startRow: 0, endRow: 0, startCol: 0, endCol: 1 }]
    if (mode === 'frozen') { source.frozenRows = 1; source.frozenCols = 1; source.hiddenRows = [2] }
    if (mode === 'rich-fonts') {
      Object.assign(source.cells['0:0'].style, { rotation: 0, shrinkToFit: false, indent: 0, wrap: false, wrapStrategy: 'overflow' })
      source.cells['3:4'].style = copy(source.cells['0:0'].style)
      source.cells['3:4'].richText = [{ text: '00123', fontSize: 32, color: '#ff0000', id: 'target-run', vendor: { keep: true } }]
    }
    if (mode === 'conditional' || mode === 'conditional-merged') {
      for (const cell of Object.values(source.cells)) cell.style = defaultCellStyle()
      source.conditionalFormats = [
        { id: 'painter-cf-source', type: 'expression', ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }], operator: 'greaterThan', formula1: '=A1>0', style: { fill: '#35a65f' }, priority: 1, stopIfTrue: true, metadata: { vendor: { keep: true } } },
        { id: 'painter-cf-target', type: 'cellIs', ranges: [{ startRow: 3, endRow: 4, startCol: 3, endCol: 4 }], operator: 'greaterThan', formula1: '0', style: { fill: '#dc3344' }, priority: 2, stopIfTrue: false },
      ]
    }
    if (mode === 'conditional-boundary' || mode === 'conditional-value-formula') {
      for (const target of model.sheets) {
        for (const cell of Object.values(target.cells)) cell.style = defaultCellStyle()
        for (const [row, value] of [[0, 7], [1, 2], [2, 9], [3, 6], [4, 10]]) target.cells[row + ':0'] = createCell(row, 0, value)
      }
      source.conditionalFormats = [{ id: 'painter-cf-boundary', type: 'expression', ranges: [{ startRow: 1, endRow: 4, startCol: 0, endCol: 0 }],
        operator: 'greaterThan', formula1: '=A1>5', style: { fill: '#35a65f', vendor: { style: ['keep'] } }, priority: 1, stopIfTrue: false,
        vendor: { root: ['keep'] }, config: { custom: { config: ['keep'] } }, metadata: { vendor: { keep: ['keep'] } } }]
      if (mode === 'conditional-value-formula') Object.assign(source.conditionalFormats[0], { type: 'highlightCell', subType: 'formula', formula1: '', value: '=A1>5' })
    }
    if (mode === 'conditional-imported') {
      source.conditionalFormats = [
        { id: 'cf-imported-expression', type: 'highlightCell', subType: 'formula', ranges: [{ startRow: 0, endRow: 3, startCol: 0, endCol: 0 }],
          operator: 'greaterThan', formula1: '=UNSUPPORTED([VendorColumn])', style: { fill: '#35a65f' }, priority: 1, stopIfTrue: false, metadata: { vendor: ['keep'] } },
        { id: 'cf-imported-number', type: 'cellIs', ranges: [{ startRow: 3, endRow: 3, startCol: 3, endCol: 3 }],
          operator: 'greaterThan', formula1: '=UNSUPPORTED([VendorColumn])', style: { fill: '#35a65f' }, priority: 2, stopIfTrue: false },
      ]
    }
    if (mode === 'conditional-independent') {
      source.conditionalFormats = [
        { id: 'cf-independent-first', type: 'cellIs', ranges: [{ startRow: 0, endRow: 3, startCol: 0, endCol: 0 }],
          operator: 'greaterThan', formula1: '5', style: { fill: '#35a65f' }, priority: 1, stopIfTrue: false, metadata: { vendor: ['first'] } },
        { id: 'cf-independent-second', type: 'cellIs', ranges: [{ startRow: 3, endRow: 4, startCol: 3, endCol: 3 }],
          operator: 'greaterThan', formula1: '0', style: { fill: '#dc3344' }, priority: 2, stopIfTrue: false },
        { id: 'cf-independent-locked', type: 'cellIs', ranges: [{ startRow: 10, endRow: 10, startCol: 13, endCol: 13 }],
          operator: 'greaterThan', formula1: '0', style: { fill: '#3344dd' }, priority: 3, stopIfTrue: false, metadata: { vendor: ['locked'] } },
      ]
    }
    if (mode === 'conditional-scope') {
      source.conditionalFormats = [
        { id: 'cf-scope-first', type: 'cellIs', ranges: [{ startRow: 0, endRow: 3, startCol: 0, endCol: 0 },
          { startRow: 14, endRow: 14, startCol: 9, endCol: 9 }],
          operator: 'greaterThan', formula1: '5', style: { fill: '#35a65f' }, priority: 4, stopIfTrue: false,
          config: { custom: { source: ['first'] } }, metadata: { source: ['first'] } },
        { id: 'cf-scope-hidden', type: 'cellIs', ranges: [{ startRow: 10, endRow: 10, startCol: 13, endCol: 13 }],
          operator: 'greaterThan', formula1: '0', style: { fill: '#3344dd' }, priority: 9, stopIfTrue: false,
          metadata: { source: ['hidden'] } },
        { id: 'cf-scope-last', type: 'cellIs', ranges: [{ startRow: 3, endRow: 4, startCol: 3, endCol: 3 }],
          operator: 'greaterThan', formula1: '0', style: { fill: '#dc3344' }, priority: 13, stopIfTrue: false },
      ]
    }
    for (const sheet of model.sheets) for (const cell of Object.values(sheet.cells)) {
      cell.authoredStyle = copy(cell.style)
      cell.dataType ??= cell.formula ? 'formula' : typeof cell.value === 'number' ? 'number' : typeof cell.value === 'boolean' ? 'boolean' : cell.value === null ? 'blank' : 'text'
      cell.cachedDataType ??= null
      cell.hyperlink ??= null
    }
    replace(applyExcelWorkbookView(model, toExcelWorkbookView(model))); studio.editor.history.clear(model.id); executed.length = 0; emitted = 0; requests.length = 0; valueChanges.length = 0
  },
  protect: (target, viewState = 'othersCanView') => {
    const model = copy(current())
    model.sheets[0].rangeProtectionRules = [{ id: 'locked-painter', permissionId: 'locked-painter-p', ownerUserId: 'owner', allowedUserIds: [], editState: 'onlyMe', viewState, description: '', ranges: [target] }]
    replace(model)
  },
  removeSource: () => { const model = copy(current()); model.sheets = model.sheets.filter(item => item.id !== 'painter-main'); model.activeSheetId = 'painter-second'; replace(model) },
  pointerId: () => pointerId,
  sceneAt: (address, sheetId) => {
    const view = renderedWorkbook(), position = parseCellKey(address), rendered = view.sheets.find(item => item.id === (sheetId ?? current().activeSheetId)) ?? view.sheets[0]
    const geometry = new SpreadsheetGeometry(rendered), viewport = { width: 1600, height: 800, scrollLeft: 0, scrollTop: 0, zoom: 1 }
    const rect = geometry.cellRect(position.row, position.col, viewport)
    const scene = createSpreadsheetScene(geometry, viewport, { activeCell: '', selectedCells: [], selectedRanges: [], suppressFillHandle: true })
    const cellCommands = scene.commands.filter(item => 'x' in item && 'y' in item
      && item.x >= rect.x && item.x < rect.x + rect.width && item.y >= rect.y && item.y < rect.y + rect.height)
    return {
      rect,
      fills: cellCommands.filter(item => item.kind === 'rect' && item.x === rect.x && item.y === rect.y
        && item.width === rect.width && item.height === rect.height).map(item => item.fill),
      rectColors: cellCommands.filter(item => item.kind === 'rect').map(item => item.fill),
      text: cellCommands.filter(item => item.kind === 'text').map(item => item.text),
      fonts: cellCommands.filter(item => item.kind === 'text').map(item => item.font),
    }
  },
  rect: (address, header) => {
    const position = parseCellKey(address), element = document.querySelector('.spreadsheet-canvas'), scroll = element.querySelector('.canvas-scroll'), bounds = element.getBoundingClientRect()
    const view = renderedWorkbook(), sheet = view.sheets.find(item => item.id === current().activeSheetId) ?? view.sheets[0], geometry = new SpreadsheetGeometry(sheet)
    const rect = geometry.cellRect(position.row, position.col, { width: bounds.width, height: bounds.height, scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop, zoom: Number(document.querySelector('.sheet-zoom-value')?.textContent?.replace('%', '')) / 100 || 1 })
    return { x: bounds.left + (header === 'row' ? 12 : rect.x + Math.min(12, rect.width / 2)), y: bounds.top + (header === 'column' ? 12 : rect.y + rect.height / 2) }
  },
  markerPixels: async () => {
    await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))
    const canvas = document.querySelector('.canvas-surface canvas'), context = canvas.getContext('2d'), data = context.getImageData(0, 0, Math.min(canvas.width, 230), Math.min(canvas.height, 100)).data
    let hash = 2166136261; for (const value of data) hash = Math.imul(hash ^ value, 16777619)
    return hash >>> 0
  },
}
let app = createApp({ render: () => h(ConfigProvider, { direction: direction.value, theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm, token: { colorPrimary: '#3064c7' } } }, {
  default: () => h(ExcelWorkbench, { ref: workbenchRef,
    key: standalone ? 'standalone-painter' : retainedHost ? 'retained-painter' : unitKey('workbook', studio.editor.workbook.model.id, studio.editor.history.units[studio.editor.workbook.model.id]),
    modelValue: standalone ? view.value : undefined, studioWorkbookModel: standalone ? undefined : studio.editor.workbook.model,
    studio: standalone ? undefined : studio, canUndo: studio.editor.canUndo, canRedo: studio.editor.canRedo, ribbonVariant: variant.value,
    'onUpdate:modelValue': value => { emitted++; if (standalone) { pendingStandaloneView = value; view.value = value } },
    onUndo: () => api.getActiveWorkbook().undo(), onRedo: () => api.getActiveWorkbook().redo(), onNotify: value => notices.push(copy(value)),
  }),
}) })
app.mount('#app')
window.addEventListener('pagehide', () => window.painterFixture.dispose(), { once: true })
