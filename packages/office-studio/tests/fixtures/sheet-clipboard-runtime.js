
import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { createApp, h, nextTick, ref, shallowRef, watch } from 'vue'
import { ConfigProvider, Form, FormItem, Input, theme } from 'antdv-next'
import { OfficeStudio } from '../../src/api/office-studio'
import { FOffice } from '../../src/api/facade'
import ExcelWorkbench from '../../src/components/ExcelWorkbench.vue'
import { createBlankWorkbook, createBlankSheet, createCell } from '../../src/domain/model'
import { createChartDefinition } from '../../src/features/charts/chart-engine'
import { sheetColumnWidth } from '../../src/domain/sheet-axis'
import { applyExcelWorkbookView, parseCellKey, toExcelWorkbookView } from '../../src/services/excelViewAdapter'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout'
import { createSpreadsheetScene } from '../../src/rendering/spreadsheet/scene'
import { parseSheetClipboardHtml } from '../../src/features/sheet-workbench/sheet-clipboard-content'
const copy = value => JSON.parse(JSON.stringify(value))
function prepareFixtureStyles(value) {
  for (const sheet of value.sheets) for (const cell of Object.values(sheet.cells)) {
    cell.style.wrapStrategy ??= cell.style.wrap ? 'wrap' : 'overflow'
    cell.authoredStyle = copy(cell.style)
    cell.styleMaterialized = true
  }
  return value
}
const original = createBlankWorkbook()
const fixtureSearch = new URLSearchParams(location.search)
original.id = fixtureSearch.get('unit') ?? 'clipboard-browser-fixture'; original.name = '剪贴板工作台'; original.calculationMode = 'manual'
original.sheets = ['Source', 'Report'].map((name, index) => ({ ...createBlankSheet(name), id: 'clipboard-browser-sheet-' + index,
  rowCount: 80, columnCount: 12, defaultColumnWidth: 110, defaultRowHeight: 28 }))
original.activeSheetId = original.sheets[0].id
const rich = createCell(0, 0, 'rich')
rich.richText = [{ id: 'bold', text: 'ri', font: { bold: true }, vendor: { keep: 1 } }, { id: 'italic', text: 'ch', font: { italic: true } }]
rich.hyperlink = 'https://example.test'; rich.metadata = { vendor: { keep: true } }; rich.style.fill = '#ffeeaa'
original.sheets[0].cells['0:0'] = rich
original.sheets[0].cells['0:1'] = { ...createCell(0, 1, 5), formula: '=A2+$A$2', dataType: 'formula', cachedDataType: 'number', display: '5' }
original.sheets[0].cells['1:0'] = createCell(1, 0, 5)
original.sheets[0].columnWidths = { 0: 123, 1: 156 }
prepareFixtureStyles(original)
const standalone = new URLSearchParams(location.search).has('standalone')
let base = copy(original), clipboard = { text: '', html: '' }, delayed = false, readCount = 0, canceled = false
const pending = [], writes = [], nativeEvents = [], commands = [], notices = [], updates = [], valueChanges = [], dimensionChanges = [], changeEvents = []
function items(content) {
  if (content.media) return [{ types: ['image/png'], getType: async () => new Blob(['media'], { type: 'image/png' }) }]
  if (!content.text && !content.html) return []
  const values = { ...(content.text === undefined ? {} : { 'text/plain': content.text }), ...(content.html ? { 'text/html': content.html } : {}) }
  return [{ types: Object.keys(values), getType: async type => new Blob([values[type]], { type }) }]
}
const browserClipboard = {
  read: async () => { readCount++; return delayed ? new Promise(resolve => pending.push(content => resolve(items(content)))) : items(clipboard) },
  readText: async () => clipboard.text ?? '',
  write: async values => {
    const entry = values[0], text = entry.types.includes('text/plain') ? await (await entry.getType('text/plain')).text() : ''
    const html = entry.types.includes('text/html') ? await (await entry.getType('text/html')).text() : ''
    clipboard = { text, html }; writes.push(copy(clipboard))
  },
  writeText: async text => { clipboard = { text, html: '' }; writes.push(copy(clipboard)) },
}
const readerAvailable = !new URLSearchParams(location.search).has('no-reader')
if (!fixtureSearch.has('native-clipboard')) {
  Object.defineProperty(navigator, 'clipboard', { configurable: true, value: readerAvailable ? browserClipboard : {} })
}
function connect(studio) {
  studio.regionalSettings.setRegion('en-US')
  studio.events.addEvent('BeforeCommandExecute', event => {
    commands.push({ id: event.id, params: copy(event.params ?? {}) })
    if (canceled && event.id.startsWith('sheet.command.paste')) event.cancel = true
  })
  studio.events.addEvent('SheetValueChanged', event => { valueChanges.push(copy(event)); changeEvents.push({ kind: 'value', ...copy(event) }) })
  studio.events.addEvent('SheetDimensionsChanged', event => { dimensionChanges.push(copy(event)); changeEvents.push({ kind: 'dimension', ...copy(event) }) })
  return studio
}
const owner = shallowRef(standalone ? undefined : connect(new OfficeStudio({ workbook: original })))
const view = ref(toExcelWorkbookView(owner.value ? owner.value.editor.workbook.model : base))
if (standalone) delete view.value.id
const dark = ref(false), variant = ref('classic'), outside = ref('native text')
watch([dark, owner], ([isDark, studio]) => studio?.toggleDarkMode(isDark), { immediate: true, flush: 'sync' })
const hidePasteOptions = ref(false), clipboardContext = ref({}), clipboardPermission = shallowRef()
const operationPermissions = ref({})
watch(() => owner.value?.editor.workbook.model, model => { if (model) view.value = toExcelWorkbookView(model) }, { flush: 'sync' })
const current = () => owner.value ? owner.value.editor.workbook.model : base
const api = () => FOffice.newAPI(owner.value)
function replace(value) {
  prepareFixtureStyles(value)
  if (owner.value) owner.value.editor.workbook.replace(value)
  else { base = value; view.value = toExcelWorkbookView(value); delete view.value.id }
}
window.sheetClipboardFixture = {
  parseSheetClipboardHtml,
  snapshot: () => copy(current()), commands: () => copy(commands), notifications: () => copy(notices),
  valueChanges: () => copy(valueChanges), dimensionChanges: () => copy(dimensionChanges), changeEvents: () => copy(changeEvents),
  columnWidth: (column, sheet = 0) => sheetColumnWidth(current().sheets[sheet], column),
  nativeEvents: () => copy(nativeEvents), board: () => copy(clipboard), writes: () => copy(writes), reads: () => readCount,
  setBoard: content => { clipboard = copy(content) }, delay: value => { delayed = value; if (value) { readCount = 0; pending.length = 0 } },
  resolveRead: (index, content) => { if (!pending[index]) throw new Error('No pending clipboard read'); pending[index](copy(content)) },
  selection: () => owner.value ? copy(owner.value.getSelectionState()) : undefined,
  history: () => { const studio = owner.value, unit = studio?.editor.history.units[studio.activeWorkbookId]
    return { hasStudio: Boolean(studio), undo: unit?.undo.length ?? 0, redo: unit?.redo.length ?? 0, updates: updates.length,
      revision: studio?.getWorkbookRevision(studio.activeWorkbookId) } },
  cancel: value => { canceled = value }, appearance: (value, layout = 'classic') => { dark.value = value; variant.value = layout },
  hidePasteOptions: value => { hidePasteOptions.value = value },
  clipboardContext: value => { clipboardContext.value = copy(value) },
  permission: (point, allowed) => {
    operationPermissions.value = { ...operationPermissions.value, [point]: allowed }
    clipboardPermission.value = request => operationPermissions.value[request.point] !== false
  },
  activeRangeList: () => {
    const sheet = api().getActiveWorkbook().getActiveSheet()
    sheet.setActiveRangeList([sheet.getRange('A1'), sheet.getRange('F5:G6')], { activeRangeIndex: 0, primary: { row: 0, column: 0 } })
  },
  switchSheet: index => api().getActiveWorkbook().getSheetBySheetId('clipboard-browser-sheet-' + index).activate(),
  switchUnit: () => api().createWorkbook({ ...copy(original), id: 'clipboard-browser-other' }),
  edit: () => api().getActiveWorkbook().getActiveSheet().getRange('J12').setValue('new edit'),
  reopenSameId: () => replace(copy(current())),
  reopenSaved: () => {
    const saved = api().getActiveWorkbook().save()
    api().createWorkbook({ ...saved, id: saved.id + '-reopened' })
  },
  addForeignChartData: () => {
    const model = copy(current()), [sheet, data] = model.sheets
    data.cells['0:0'] = createCell(0, 0, 'Label'); data.cells['0:1'] = createCell(0, 1, 'Value')
    data.cells['1:0'] = createCell(1, 0, 'Hidden'); data.cells['1:1'] = createCell(1, 1, 15)
    data.cells['2:0'] = createCell(2, 0, 'Shown')
    data.cells['2:1'] = { ...createCell(2, 1, 27), formula: '=B4+13', dataType: 'formula', cachedDataType: 'number' }
    data.cells['3:1'] = createCell(3, 1, 14)
    data.hiddenRows = [1]
    model.charts = [createChartDefinition(model, sheet.id, { type: 'line',
      source: { sheetId: data.id, range: { startRow: 0, endRow: 2, startCol: 0, endCol: 1 }, orientation: 'columns' },
      categoryField: 0, valueFields: [1], position: { x: 140, y: 70 }, size: { width: 220, height: 125 } }, 'native-range-chart')]
    replace(model)
  },
  addForeignArrayChartData: kind => {
    const model = copy(current()), [sheet, data] = model.sheets, formula = '={10;20;30}'
    data.cells = { '2:0': createCell(2, 0, 'Array child'), '3:0': createCell(3, 0, 'Last child'),
      '1:1': { ...createCell(1, 1, 10), formula, dataType: 'formula', cachedDataType: 'number',
        metadata: kind === 'fixed' ? { nativeFormula: { type: 'array', formula, fixed: { rows: 3, columns: 1 } } }
          : { formulaSpill: { version: 1, rows: 3, columns: 1 } } } }
    for (const [row, value] of [[2, 20], [3, 30]]) data.cells[row + ':1'] = { ...createCell(row, 1, value),
      ...(kind === 'fixed' ? {} : { metadata: { formulaSpillOwner: { version: 1, sheetId: data.id,
        row: 1, column: 1, rowOffset: row - 1, columnOffset: 0 } } }) }
    model.charts = [createChartDefinition(model, sheet.id, { type: 'line',
      source: { sheetId: data.id, range: { startRow: 2, endRow: 3, startCol: 0, endCol: 1 }, orientation: 'columns' },
      categoryField: 0, valueFields: [1], position: { x: 140, y: 70 }, size: { width: 220, height: 125 } }, 'native-array-chart')]
    prepareFixtureStyles(model); replace(model)
  },
  nativeRoundtrip: async () => {
    const studio = owner.value
    const { bytes } = await studio.executeCommand('office.command.export-model', { model: current(), options: { format: 'xlsx' } })
    const parser = studio.createParserClient()
    try { return copy((await parser.parse(new File([bytes], 'Clipboard objects.xlsx'))).model) }
    catch (error) {
      window.clipboardRoundtripFailure = { bytes: Array.from(bytes), code: error.code, diagnostics: error.diagnostics }
      throw new Error(error.message + ': ' + JSON.stringify({ code: error.code, diagnostics: error.diagnostics }))
    } finally { parser.dispose() }
  },
  richFormats: () => {
    const value = copy(current()), source = createCell(0, 0, 'source'), target = createCell(4, 4, 'target runs')
    source.style.font = { family: 'Courier New', size: 16, bold: true, italic: false, underline: true, strike: false, color: '#123456' }
    source.richText = [{ id: 'source-run', text: 'source', font: { family: 'Arial', size: 40 } }]
    source.authoredStyle = copy(source.style); target.style = copy(source.style); target.authoredStyle = copy(target.style)
    target.richText = [
      { id: 'target-first', text: 'target ', hyperlink: 'https://target.test/run', vendor: { keep: 1 },
        font: { family: 'Arial', size: 32, bold: false, italic: true, underline: false, strike: true, color: '#ff0000', language: 'ja-JP' } },
      { id: 'target-second', text: 'runs', fontFamily: 'Arial', fontSize: 28, bold: false, italic: true,
        underline: false, strike: true, color: '#ff0000', vendor: { keep: 2 } },
    ]
    target.hyperlink = 'https://target.test/cell'; target.metadata = { vendor: { retain: true } }
    value.sheets[0].cells['0:0'] = source; value.sheets[0].cells['4:4'] = target
    value.sheets[0].dataValidations = [{ id: 'reject-value-edits', type: 'custom', formula1: '=FALSE()', allowBlank: false,
      showErrorMessage: true, errorStyle: 'stop', error: 'Value edits are blocked', ranges: [{ startRow: 4, endRow: 4, startCol: 4, endCol: 4 }] }]
    replace(value); owner.value?.editor.history.clear(owner.value.activeWorkbookId); valueChanges.length = 0
  },
  specialPasteModes: () => {
    const value = copy(current()), source = value.sheets[0].cells['0:0'], target = createCell(4, 4, 'old text')
    source.richText = [
      { id: 'source-first', text: 'ri', font: { family: 'Arial', size: 24 }, vendor: { keep: 1 } },
      { id: 'source-second', text: 'ch', font: { family: 'Times New Roman', size: 18, italic: true } },
    ]
    source.style.border = { top: { style: 'thin', color: '#cc3300' } }; source.authoredStyle = copy(source.style)
    target.style.font.family = 'Courier New'; target.style.font.size = 16
    target.style.border = { bottom: { style: 'double', color: '#224466' } }; target.authoredStyle = copy(target.style)
    target.richText = [{ id: 'target-run', text: 'old text', font: { family: 'Arial', size: 32 } }]
    target.hyperlink = 'https://target.test/cell'; target.metadata = { vendor: { keep: true } }
    value.sheets[0].cells['0:2'] = createCell(0, 2, 8); value.sheets[0].cells['4:4'] = target
    value.sheets[0].cells['4:5'] = { ...createCell(4, 5, 92), formula: '=90+2', dataType: 'formula', cachedDataType: 'number', display: '92' }
    value.sheets[0].cells['4:6'] = createCell(4, 6, 'old number')
    value.sheets[0].columnWidths = { 0: 123, 1: 156, 2: 0, 4: 190, 5: 200, 6: 180 }; value.sheets[0].hiddenColumns = [5]
    replace(value); owner.value?.editor.history.clear(owner.value.activeWorkbookId)
    valueChanges.length = 0; dimensionChanges.length = 0; changeEvents.length = 0
  },
  sceneAt: address => {
    const position = parseCellKey(address), rendered = view.value.sheets.find(sheet => sheet.id === current().activeSheetId)
    const geometry = new SpreadsheetGeometry(rendered), viewport = { width: 1440, height: 900, scrollLeft: 0, scrollTop: 0, zoom: 1 }
    const rect = geometry.cellRect(position.row, position.col, viewport)
    const scene = createSpreadsheetScene(geometry, viewport, { activeCell: '', selectedCells: [], selectedRanges: [], suppressFillHandle: true })
    const text = scene.commands.filter(command => command.kind === 'text'
      && command.x >= rect.x && command.x < rect.x + rect.width && command.y >= rect.y && command.y < rect.y + rect.height)
    return { text: text.map(command => command.text), fonts: text.map(command => command.font) }
  },
  replaceHost: async () => {
    const previous = owner.value; owner.value = connect(new OfficeStudio({ workbook: copy(current()) }))
    view.value = toExcelWorkbookView(owner.value.editor.workbook.model); await nextTick(); previous.dispose()
  },
  validation: () => {
    const value = copy(current()); value.sheets[0].dataValidations = [{ id: 'stop', type: 'whole', operator: 'between', formula1: '1', formula2: '2',
      allowBlank: false, errorStyle: 'stop', errorTitle: '范围', error: '1 到 2', ranges: [{ startRow: 0, endRow: 0, startCol: 1, endCol: 1 }, { startRow: 4, endRow: 4, startCol: 5, endCol: 5 }] }]
    replace(value); owner.value?.editor.history.clear(owner.value.activeWorkbookId)
  },
  protection: () => {
    const value = copy(current()); value.sheets[0].rangeProtectionRules = [{ id: 'locked', permissionId: 'locked-permission', ownerUserId: 'remote',
      allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView', description: '', ranges: [{ startRow: 4, endRow: 4, startCol: 4, endCol: 5 }] }]
    replace(value); owner.value?.editor.history.clear(owner.value.activeWorkbookId)
  },
  columnWidthProtection: () => {
    const value = copy(current()); value.sheets[0].rangeProtectionRules = [{ id: 'width-protection', permissionId: 'width-permission', ownerUserId: 'local-user',
      allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView', description: '', ranges: [{ startRow: 10, endRow: 10, startCol: 4, endCol: 4 }] }]
    replace(value); owner.value?.editor.history.clear(owner.value.activeWorkbookId)
  },
  revokeColumnWidthPermission: () => {
    const rule = current().sheets[0].rangeProtectionRules?.find(value => value.id === 'width-protection')
    if (!rule) throw new Error('Missing column width protection fixture')
    // Simulate an independent permission update without replacing content or its history generation.
    rule.ownerUserId = 'remote-user'
    clipboardPermission.value = request => operationPermissions.value[request.point] !== false
  },
  tableAndChartSource: () => {
    const value = copy(current()), sheetId = value.sheets[0].id, range = { startRow: 0, endRow: 1, startCol: 0, endCol: 1 }
    value.sheets[0].cells['1:1'] = createCell(1, 1, 8)
    value.tables = [{ id: 'table-browser', name: 'SourceTable', sheetId, range,
      columns: [{ id: 'column-a', name: 'A' }, { id: 'column-b', name: 'B' }], showHeaderRow: true, showTotalsRow: false, styleName: 'TableStyleMedium2' }]
    value.charts = [{ id: 'chart-browser', sheetId, type: 'bar', source: { range, orientation: 'columns' },
      position: { x: 300, y: 200 }, size: { width: 400, height: 250 }, title: 'Reference',
      legend: { visible: true, position: 'bottom' }, categoryField: 0, valueFields: [1],
      xAxis: { scaleType: 'linear' }, yAxis: { scaleType: 'linear' }, revision: 0 }]
    replace(value); owner.value?.editor.history.clear(owner.value.activeWorkbookId)
  },
  freeze: () => {
    const value = copy(current()); value.sheets[0].frozenRows = 1; value.sheets[0].frozenCols = 1; replace(value)
  },
  standaloneSame: () => {
    const value = copy(current()); value.sheets[0].cells['0:0'] = createCell(0, 0, 'same')
    value.sheets[0].cells['4:4'] = createCell(4, 4, 'same'); value.sheets[0].cells['4:4'].style.font.bold = true; replace(value)
  },
}
createApp({ render: () => h(ConfigProvider, { theme: {
  algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm, token: { colorPrimary: '#3064c7' },
} }, { default: () => h('main', { style: { display: 'flex', flexDirection: 'column', height: '100%' } }, [
  h(Form, { layout: 'inline', style: { padding: '4px 8px', flex: '0 0 auto' } }, { default: () => h(FormItem, { label: '外部文本' }, {
    default: () => h(Input, { value: outside.value, 'aria-label': '外部文本', onChange: event => { outside.value = event.target.value } }),
  }) }),
  h(ExcelWorkbench, {
    modelValue: view.value, studio: owner.value, ribbonVariant: variant.value,
    hidePasteOptions: hidePasteOptions.value, clipboardContext: clipboardContext.value, clipboardPermission: clipboardPermission.value,
    canUndo: owner.value?.editor.canUndo ?? false, canRedo: owner.value?.editor.canRedo ?? false,
    'onUpdate:modelValue': value => {
      updates.push(copy(value))
      if (owner.value) owner.value.editor.replaceWorkbookFromView(value, owner.value.regionalSettings.region.value)
      else { base = applyExcelWorkbookView(base, value, 'en-US'); view.value = value }
    },
    onUndo: source => api().getWorkbook(source?.workbookId ?? owner.value.activeWorkbookId)?.undo(),
    onRedo: source => api().getWorkbook(source?.workbookId ?? owner.value.activeWorkbookId)?.redo(),
    onNotify: value => notices.push(copy(value)),
  }),
]) }) }).mount('#app')
const grid = document.querySelector('.spreadsheet-canvas')
for (const kind of ['copy', 'cut', 'paste']) for (const target of [grid, document]) target.addEventListener(kind, event => {
  if (target === document && (event.target !== document.body || document.activeElement !== grid)) return
  if (event.target instanceof Element && event.target.closest('input, textarea')) return
  const content = { text: event.clipboardData?.getData('text/plain') ?? '', html: event.clipboardData?.getData('text/html') ?? '' }
  nativeEvents.push({ kind, prevented: event.defaultPrevented, ...content })
  if (kind !== 'paste' && event.defaultPrevented) clipboard = content
})
window.addEventListener('pagehide', () => owner.value?.dispose(), { once: true })
