
import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { createApp, h, KeepAlive, ref, watch } from 'vue'
import { ConfigProvider, theme } from 'antdv-next'
import { OfficeStudio } from '../../src/api/office-studio'
import { FOffice } from '../../src/api/facade'
import { shareSheetFormulaReferenceSource } from '../../src/api/sheet-formula-reference-source-grants.ts'
import ExcelWorkbench from '../../src/components/ExcelWorkbench.vue'
import { createBlankWorkbook, createBlankSheet, createCell } from '../../src/domain/model'
import { applyExcelWorkbookView, toExcelWorkbookView } from '../../src/services/excelViewAdapter'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout'
const copy = value => JSON.parse(JSON.stringify(value))
const original = createBlankWorkbook()
original.id = 'selection-input-fixture'; original.name = '选择与输入'; original.calculationMode = 'manual'
original.sheets = (new URLSearchParams(location.search).has('formulaReference') ? ['First', "O'Neil Data"] : ['First', 'Second']).map((name, index) => ({
  ...createBlankSheet(name), id: 'selection-input-sheet-' + index, rowCount: 250, columnCount: 26,
  defaultColumnWidth: 90, defaultRowHeight: 26,
}))
original.activeSheetId = original.sheets[0].id
original.sheets[0].cells['0:0'] = createCell(0, 0, 'abcdef')
original.sheets[0].cells['0:0'].richText = [
  { id: 'first-run', text: 'ab', font: { bold: true } },
  { id: 'empty-marker', text: '', vendor: { keep: true } },
  { id: 'second-run', text: 'cd', font: { italic: true } },
  { id: 'last-run', text: 'ef', hyperlink: 'https://example.test' },
]
original.sheets[0].cells['0:1'] = createCell(0, 1, 4)
const studio = new OfficeStudio({ workbook: original }), api = FOffice.newAPI(studio)
studio.regionalSettings.setRegion('en-US')
const standalone = new URLSearchParams(location.search).has('standalone')
let base = copy(original)
const view = ref(toExcelWorkbookView(studio.editor.workbook.model))
const dark = ref(false), accent = ref('#3064c7'), variant = ref('classic'), active = ref(true), commands = [], notices = [], emitted = []
function setAccent(value) {
  accent.value = value
  const currentTheme = studio.getCurrentTheme()
  currentTheme.primary[600] = value
  studio.setTheme(currentTheme)
}
setAccent(accent.value)
let canceled = false, observerMode = undefined
let foreignSource
watch(() => studio.editor.workbook.model, model => {
  if (!standalone) view.value = toExcelWorkbookView(model)
}, { flush: 'sync' })
const current = () => standalone ? base : studio.editor.workbook.model
studio.events.addEvent('BeforeCommandExecute', event => {
  if (canceled && event.id === 'sheet.command.commit-cell-input') event.cancel = true
})
studio.events.addEvent('CommandExecuted', event => commands.push(copy(event)))
studio.events.addEvent('SheetValueChanged', event => {
  const mode = observerMode
  observerMode = undefined
  if (mode === 'reselect') api.getWorkbook(event.workbookId).getSheetBySheetId(event.sheetId).getRange('E5').activate()
  else if (mode === 'switch') {
    const model = copy(original); model.id = 'selection-input-neighbor'
    api.createWorkbook(model).getActiveSheet().getRange('D4').activate()
  } else if (mode === 'throw') throw new Error('input observation failed')
})

let referenceReadGuard
let previewRegistration, previewCalls = 0, previewResolvers = []
window.functionPreviewFixture = {
  registerPending: () => {
    previewRegistration?.dispose(); previewCalls = 0; previewResolvers = []
    previewRegistration = studio.registerAsyncFormulaFunction('PENDING_PREVIEW', () => {
      previewCalls++
      return new Promise(resolve => previewResolvers.push(resolve))
    })
  },
  calls: () => previewCalls,
  release: value => { const pending = previewResolvers; previewResolvers = []; for (const resolve of pending) resolve(value) },
  reopenCurrent: () => {
    const id = studio.activeWorkbookId, model = copy(studio.getWorkbookModel(id))
    studio.disposeUnit(id); studio.createWorkbook(model, true)
  },
}
window.formulaReferenceAuthorityFixture = {
  setSourceReadable: readable => {
    referenceReadGuard?.dispose(); referenceReadGuard = undefined
    const owner = foreignSource, unitId = owner?.activeWorkbookId
    if (!owner || !unitId) throw new Error('Open an independent reference source first')
    if (!readable) referenceReadGuard = owner.registerContentReadGuard(unitId, () => { throw new Error('Reference source read denied') })
    owner.notifyContentReadPermissionChanged(unitId)
  },
}
window.selectionInputFixture = {
  active: value => { active.value = value },
  snapshot: (id) => copy(id ? studio.getWorkbookModel(id) : current()),
  selection: () => copy(studio.getSelectionState()),
  tabOrigin: () => copy(studio.sheetSelections.getTabStart(studio.activeWorkbookId, current().activeSheetId) ?? null),
  history: (id = studio.activeWorkbookId) => {
    const unit = studio.editor.history.units[id]
    return { undo: unit?.undo.length ?? 0, redo: unit?.redo.length ?? 0, emits: emitted.length,
      revision: studio.getWorkbookRevision(id), dirty: studio.editor.history.isDirty(id) }
  },
  commands: () => copy(commands), notifications: () => copy(notices),
  fillSession: () => copy(studio.sheetFill.getView(studio.activeWorkbookId) ?? null),
  fillCommand: (id, params = {}) => api.executeCommandSync(id, { unitId: studio.activeWorkbookId,
    subUnitId: current().activeSheetId, ...params }),
  errors: () => studio.getEventListenerErrors().map(item => ({ name: item.eventName, error: String(item.error) })),
  openReferenceSource: (separateStudio = false) => {
    const model = createBlankWorkbook()
    model.id = 'selection-input-external-source'; model.name = "Quarter's Source.xlsx"; model.calculationMode = 'manual'
    const sheet = model.sheets[0]
    sheet.name = "Peer Data"; sheet.cells['0:0'] = createCell(0, 0, 41); sheet.cells['1:0'] = createCell(1, 0, 1)
    sheet.cells['0:1'] = createCell(0, 1, 'outside')
    if (separateStudio) {
      foreignSource = new OfficeStudio({ workbook: model })
      shareSheetFormulaReferenceSource(foreignSource, model.id, studio, studio.activeWorkbookId)
    } else studio.createWorkbook(model, false)
    return model.id
  },
  nativeReferenceRoundtrip: async (sourceId) => {
    const author = studio.getWorkbookModel(studio.activeWorkbookId)
    const { bytes } = await studio.executeCommand('office.command.export-model', { model: author, options: { format: 'xlsx' } })
    studio.disposeUnit(sourceId)
    const parser = studio.createParserClient()
    try { return copy((await parser.parse(new File([bytes], 'External formula.xlsx'))).model) }
    finally { parser.dispose() }
  },
  appearance: (value, layout = 'classic') => { dark.value = value; studio.toggleDarkMode(value); variant.value = layout },
  accent: setAccent,
  themeState: () => {
    const token = theme.getDesignToken(studio.workbenchTheme.config.value)
    return { dark: studio.isDarkMode(), primary: studio.getCurrentTheme().primary[600],
      focusShadow: `inset 0 0 0 ${token.lineWidth}px ${token.colorPrimaryHover}, inset 0 0 0 ${token.lineWidth + token.controlOutlineWidth}px ${token.controlOutline}` }
  },
  cancel: value => { canceled = value }, observer: mode => { observerMode = mode },
  select: (addresses, options = {}) => {
    const sheet = api.getActiveWorkbook().getActiveSheet()
    sheet.setActiveRangeList(addresses.map(address => sheet.getRange(address)), options)
  },
  switchSheet: id => { api.getActiveWorkbook().getSheetBySheetId(id).activate() },
  seed: ({ entries = [], definedNames, merges = [], hiddenRows = [], hiddenColumns = [], rowHiddenSpans, columnHiddenSpans, freeze, omitDimensions = false } = {}) => {
    const next = copy(current()), sheet = next.sheets.find(item => item.id === next.activeSheetId)
    if (definedNames) next.metadata = { ...next.metadata, definedNames: copy(definedNames) }
    sheet.cells = {}
    for (const { row = 0, column = 0, value, richText, formula, style, pattern = 'General' } of entries) {
      const cell = createCell(row, column, value)
      cell.style.numberFormat = pattern
      if (richText) cell.richText = copy(richText)
      if (formula) { cell.formula = formula; cell.dataType = 'formula'; cell.cachedDataType = null; cell.display = formula }
      if (style) cell.style = { ...cell.style, ...copy(style), font: { ...cell.style.font, ...copy(style.font ?? {}) } }
      cell.authoredStyle = { numberFormat: pattern, ...copy(style ?? {}) }
      sheet.cells[row + ':' + column] = cell
    }
    sheet.mergedRanges = merges; sheet.hiddenRows = hiddenRows; sheet.hiddenColumns = hiddenColumns
    if (omitDimensions) { delete sheet.rowCount; delete sheet.columnCount }
    sheet.rowHiddenSpans = rowHiddenSpans; sheet.columnHiddenSpans = columnHiddenSpans
    sheet.frozenRows = freeze?.rows ?? 0; sheet.frozenCols = freeze?.columns ?? 0
    sheet.dataValidations = undefined
    if (standalone) { base = next; view.value = toExcelWorkbookView(next) }
    else { studio.editor.workbook.replace(next); studio.editor.history.clear(studio.activeWorkbookId) }
    emitted.length = 0; notices.length = 0; commands.length = 0
  },
  validation: errorStyle => {
    const book = api.getActiveWorkbook(), sheet = book.getActiveSheet()
    sheet.setDataValidation('A1', { type: 'whole', operator: 'between', formula1: '1', formula2: '20',
      allowBlank: false, errorStyle, errorTitle: '整数范围', error: '请输入 1 到 20。' })
    studio.editor.history.clear(book.getId())
  },
  reopen: value => { api.createWorkbook({ ...copy(value), id: 'selection-input-reopened' }) },
  rect: (row, column, merged = true, referenceSource) => {
    const element = document.querySelector(referenceSource ? '.sheet-external-formula-picker .spreadsheet-canvas' : '.spreadsheet-canvas')
    const scroll = element.querySelector('.canvas-scroll'), bounds = element.getBoundingClientRect()
    const rendered = referenceSource ? toExcelWorkbookView(studio.getWorkbookModel(referenceSource)) : view.value
    const sheet = rendered.sheets.find(item => item.id === rendered.activeSheetId)
    const rect = new SpreadsheetGeometry(sheet).cellRect(row, column, {
      width: bounds.width, height: bounds.height, scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop, zoom: 1,
    }, merged)
    return { x: bounds.left + rect.x, y: bounds.top + rect.y, width: rect.width, height: rect.height }
  },
}
createApp({ render: () => h(ConfigProvider, {
  theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm, token: { colorPrimary: accent.value } },
}, { default: () => h(KeepAlive, {}, { default: () => active.value ? h(ExcelWorkbench, {
  modelValue: view.value, studio: standalone ? undefined : studio, ribbonVariant: variant.value,
  canUndo: studio.editor.canUndo, canRedo: studio.editor.canRedo,
  'onUpdate:modelValue': value => {
    emitted.push(copy(value))
    if (standalone) { base = applyExcelWorkbookView(base, value, 'en-US'); view.value = value }
    else studio.editor.replaceWorkbookFromView(value, studio.regionalSettings.region.value)
  },
  onUndo: () => api.getActiveWorkbook().undo(), onRedo: () => api.getActiveWorkbook().redo(),
  onNotify: value => notices.push(copy(value)),
}) : null }) }) }).mount('#app')
window.addEventListener('pagehide', () => { foreignSource?.dispose(); studio.dispose() }, { once: true })
