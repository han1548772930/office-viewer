import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { createApp, h, nextTick, ref, shallowRef, watch } from 'vue'
import { ConfigProvider, theme } from 'antdv-next'
import { OfficeStudio, FOffice } from '../../src/index.ts'
import { PIVOT_CHART_COMMANDS } from '../../src/features/pivot/services/pivot-chart-api-types.ts'
import { toExcelWorkbookView } from '../../src/services/excelViewAdapter.ts'
import { getSheetDrawingSelection, setSheetDrawingSelection } from '../../src/api/sheet-drawing-selection.ts'
import { WorkbenchDisplayKey } from '../../src/platform/workbench-display.ts'
import ExcelWorkbench from '../../src/components/ExcelWorkbench.vue'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout.ts'
import { pivotChartUIIds as ids, pivotChartUIRange as sourceRange, pivotChartUIWorkbook } from './pivot-chart-ui-fixture.js'

// Real Ant/Canvas/Facade/history fixture. Command delays release into the actual host dispatch.
const slot = shallowRef(), view = ref(), dark = ref(false), variant = ref('classic'), display = ref({ chrome: 'full', zoom: 100 })
watch([dark, slot], ([isDark, studio]) => studio?.toggleDarkMode(isDark), { immediate: true, flush: 'sync' })
const commands = [], notices = [], pendingMutations = []
const executeCommand = OfficeStudio.prototype.executeCommand
const delayedKinds = new Set()
const commandIds = PIVOT_CHART_COMMANDS
let app, stopView
const json = value => value === undefined ? undefined : JSON.parse(JSON.stringify(value))
const studio = () => slot.value, facade = () => FOffice.newAPI(studio()), book = () => facade().getActiveWorkbook()
const unitId = () => book().getId(), model = () => studio().getWorkbookModel(unitId())
async function settled() { await nextTick(); await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))); await nextTick() }
function state() {
  const value = model(), history = studio().editor.history.units[value.id]
  return { model: json(value), revision: studio().getWorkbookRevision(value.id), userId: studio().currentUserId,
    navigationGeneration: studio().workbenchNavigationGeneration,
    cellSelections: Object.fromEntries(value.sheets.map(sheet => [sheet.id, json(studio().getSelectionState(value.id, sheet.id))])),
    generation: studio().editor.history.captureSavepoint(value.id).generation,
    selection: json(getSheetDrawingSelection(studio(), value.id, value.activeSheetId)),
    history: { undo: history?.undo.length ?? 0, redo: history?.redo.length ?? 0, dirty: studio().editor.history.isDirty(value.id) },
    commands: json(commands), notices: json(notices) }
}
function restoreMethods() { delayedKinds.clear(); OfficeStudio.prototype.executeCommand = executeCommand }
async function release() {
  restoreMethods(); pendingMutations.splice(0).forEach(value => value.resolve())
  app?.unmount(); app = undefined; stopView?.(); stopView = undefined; slot.value?.dispose(); slot.value = undefined; await settled()
}
async function mount(options = {}) {
  await release(); commands.length = notices.length = 0; dark.value = options.dark ?? false; variant.value = options.variant ?? 'classic'
  slot.value = new OfficeStudio({ workbook: options.model ?? pivotChartUIWorkbook(options), currentUserId: options.currentUserId })
  for (const [sheetId, ratio] of Object.entries(options.zoomRatios ?? {})) {
    if (!studio().setWorksheetZoomRatio(unitId(), sheetId, ratio)) throw new Error('Fixture worksheet zoom was rejected')
  }
  view.value = toExcelWorkbookView(model())
  stopView = watch(() => slot.value?.editor.workbook.model, value => { if (value) view.value = toExcelWorkbookView(value) }, { flush: 'sync' })
  studio().events.addEvent('CommandExecuted', event => commands.push({ id: event.id, params: json(event.params ?? {}) }))
  app = createApp({ render: () => h(ConfigProvider, { theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm } }, {
    default: () => h(ExcelWorkbench, { modelValue: view.value, studio: slot.value, ribbonVariant: variant.value,
      canUndo: studio().editor.canUndo, canRedo: studio().editor.canRedo,
      'onUpdate:modelValue': value => studio().editor.replaceWorkbookFromView(value, 'en-US'),
      onUndo: () => book().undo(), onRedo: () => book().redo(), onNotify: value => notices.push(json(value)),
    }),
  }) }).use(studio().pinia).provide(WorkbenchDisplayKey, display)
  app.mount('#app'); await settled(); return state()
}
window.pivotChartUIFixture = { ids, sourceRange, mount, state,
  cellPoint(row, column, zoomRatio) {
    const root = document.querySelector('.spreadsheet-canvas'), selected = document.querySelector('.sheet-tabs [role="tab"][aria-selected="true"]'),
      sheetId = selected?.getAttribute('data-sheet-id'), sheet = toExcelWorkbookView(model()).sheets.find(item => item.id === sheetId),
      scroll = root?.querySelector('.canvas-scroll')
    if (!root || !sheet || !scroll) throw new Error('Fixture has no displayed Canvas sheet')
    const zoom = zoomRatio ?? studio().getWorksheetZoomRatio(unitId(), sheet.id)
    const box = root.getBoundingClientRect(), rect = new SpreadsheetGeometry(sheet).cellRect(row, column, {
      width: box.width, height: box.height, scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop, zoom })
    return { x: box.left + rect.x + rect.width / 2, y: box.top + rect.y + rect.height / 2 }
  },
  async open(chartId = ids.owned, extra = {}) {
    if (chartId) {
      const chart = model().charts.find(chart => chart.id === chartId)
      if (!chart) throw new Error('Fixture chart does not exist')
      book().setActiveSheet(chart.sheetId)
      setSheetDrawingSelection(studio(), unitId(), chart.sheetId, [{ kind: 'chart', id: chartId }])
    } else {
      const report = model().pivotTables?.find(report => report.id === extra.pivotTableId)
      const sheetId = report?.anchor.subUnitId ?? extra.sourceSheetId ?? model().activeSheetId
      book().setActiveSheet(sheetId); setSheetDrawingSelection(studio(), unitId(), sheetId, [])
      const range = report ? { startRow: report.anchor.row, endRow: report.anchor.row, startColumn: report.anchor.col, endColumn: report.anchor.col }
        : extra.sourceRange ? { ...extra.sourceRange, startColumn: extra.sourceRange.startCol, endColumn: extra.sourceRange.endCol } : undefined
      if (range) book().getSheetBySheetId(sheetId).getRange(range).activate()
    }
    view.value = toExcelWorkbookView(model()); await settled()
    document.querySelector('[data-tab-id="data"]').click(); await settled()
    const trigger = [...document.querySelectorAll('[data-ribbon-item="sheet.operation.open-pivot-chart"] button')]
      .find(button => button.offsetWidth && !button.closest('[aria-hidden="true"]'))
    if (!trigger || trigger.disabled) throw new Error('The actual PivotChart Ribbon control is unavailable')
    trigger.click(); await settled(); return { result: true, ...state() }
  },
  async selectSourceRange() {
    book().setActiveSheet(ids.source); book().getSheetBySheetId(ids.source).getRange('D3:H7').activate()
    view.value = toExcelWorkbookView(model()); await settled(); return state()
  },
  async selectPivotTableCell(id = ids.primary) {
    const pivot = model().pivotTables.find(item => item.id === id)
    if (!pivot?.outputRange) throw new Error('Fixture pivot report has no output')
    book().setActiveSheet(pivot.anchor.subUnitId)
    book().getActiveSheet().getRange({ startRow: pivot.outputRange.startRow, endRow: pivot.outputRange.startRow,
      startColumn: pivot.outputRange.startCol, endColumn: pivot.outputRange.startCol }).activate()
    setSheetDrawingSelection(studio(), unitId(), pivot.anchor.subUnitId, [])
    view.value = toExcelWorkbookView(model()); await settled(); return state()
  },
  async executePivotChartUi(id, input = {}) {
    const result = await book().executePivotChartUiCommand(id, input); await settled(); return { result, ...state() }
  },
  cancelPivotChartUiOnce(id) {
    const registration = studio().events.addEvent('BeforeCommandExecute', event => {
      if (event.id !== id) return
      registration.dispose(); event.cancel = true
    })
  },
  async selectChart(id = ids.owned) {
    const chart = book().getPivotChartById(id).getInfo(); book().setActiveSheet(chart.sheetId)
    setSheetDrawingSelection(studio(), unitId(), chart.sheetId, [{ kind: 'chart', id }]); await settled(); return state()
  },
  async changeSource(value = 11) { book().getSheetBySheetId(ids.source).getRange('E4').setValue(value); await settled(); return state() },
  async changeRegion() { book().getSheetBySheetId(ids.source).getRange('D4').setValue('East'); book().getSheetBySheetId(ids.source).getRange('D6').setValue('East'); await settled(); return state() },
  async changeTitle(id = ids.owned, title = 'Changed externally') { await book().getPivotChartById(id).update({ title }); await settled(); return state() },
  async configure(id, input, context) { const result = await book().getPivotChartById(id).configure(input, context); await settled(); return { result, ...state() } },
  async switchSheet(id = ids.other) { book().setActiveSheet(id); view.value = toExcelWorkbookView(model()); await settled(); return state() },
  async changeUserWhilePending(userId = 'peer') { Object.defineProperty(studio(), 'currentUserId', { value: userId, configurable: true }); await settled(); return state() },
  async appearance(value, layout = 'classic') { dark.value = value; variant.value = layout; await settled(); return state() },
  async undo() { book().undo(); await settled(); return state() }, async redo() { book().redo(); await settled(); return state() },
  save() { return json(book().save()) },
  async reopen() { return mount({ model: json(book().save()), currentUserId: studio().currentUserId, dark: dark.value, variant: variant.value }) },
  async markSaved() { studio().editor.history.markSaved(unitId()); await settled(); return state() },
  async clearHistory() { studio().editor.history.clear(unitId()); await settled(); return state() },
  delayMutation(kind = 'configure') {
    delayedKinds.add(kind)
    OfficeStudio.prototype.executeCommand = async function(id, ...args) {
      const kind = Object.keys(commandIds).find(kind => commandIds[kind] === id)
      if (delayedKinds.has(kind)) await new Promise(resolve => pendingMutations.push({ kind, resolve }))
      return executeCommand.call(this, id, ...args)
    }
  },
  pendingMutations(kind = 'configure') { return pendingMutations.filter(value => value.kind === kind).length },
  async releaseMutation(kind = 'configure', restore = true) {
    if (restore) { delayedKinds.delete(kind); if (!delayedKinds.size) restoreMethods() }
    const index = pendingMutations.findIndex(value => value.kind === kind)
    if (index >= 0) pendingMutations.splice(index, 1)[0].resolve()
    await settled(); return state()
  },
  async dispose() { await release() },
}
await mount()
