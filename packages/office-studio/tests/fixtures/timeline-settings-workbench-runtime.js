import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { createApp, h, nextTick, ref, shallowRef, watch } from 'vue'
import { ConfigProvider, theme } from 'antdv-next'
import { CalculationMode, OfficeStudio, FOffice, FSheetSlicer } from '../../src/index.ts'
import { toExcelWorkbookView } from '../../src/services/excelViewAdapter.ts'
import { setSheetDrawingSelection, getSheetDrawingSelection } from '../../src/api/sheet-drawing-selection.ts'
import { WorkbenchDisplayKey } from '../../src/platform/workbench-display.ts'
import ExcelWorkbench from '../../src/components/ExcelWorkbench.vue'
import { timelineSettingsUiWorkbook, timelineUiIds as ids } from './timeline-settings-ui-fixture.js'
import { timelineReportTotals } from './timeline-filter-fixture.js'
import { preparePivotFixtureReports } from './prepare-pivot-fixture.js'

const slot = shallowRef(), view = ref(), dark = ref(false), variant = ref('classic'), display = ref({ chrome: 'full', zoom: 100 })
watch([dark, slot], ([isDark, studio]) => studio?.toggleDarkMode(isDark), { immediate: true, flush: 'sync' })
const commands = [], notices = [], pending = []
const originalMetadata = FSheetSlicer.prototype.getCanvasSourceMetadata
const commandIds = { settings: 'sheet.command.update-timeline-settings', presentation: 'sheet.command.update-slicer-presentation',
  range: 'sheet.command.set-timeline-date-range', clear: 'sheet.command.set-timeline-date-range', condition: 'sheet.command.set-timeline-date-condition' }
let app, stopView, originalExecute
const json = value => JSON.parse(JSON.stringify(value)), studio = () => slot.value, book = () => FOffice.newAPI(studio()).getActiveWorkbook()
const model = () => studio().getWorkbookModel(book().getId()), unitId = () => book().getId()
async function settled() { await nextTick(); await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))); await nextTick() }
function historyState() {
  const id = unitId(), history = studio().editor.history.units[id]
  return { undo: history?.undo.length ?? 0, redo: history?.redo.length ?? 0, dirty: studio().editor.history.isDirty(id) }
}
function state() {
  const value = model(), timelines = {}, controlErrors = []
  for (const control of book().getSheetBySheetId(ids.host).getTimelines()) {
    const id = control.getId()
    timelines[id] = { settings: control.getSettings(), range: control.getDateRange(), condition: control.getDateCondition() }
    try { timelines[id].info = control.getInfo() }
    catch (error) { controlErrors.push({ id, message: error instanceof Error ? error.message : String(error) }) }
  }
  return { model: json(value), timelines: json(timelines), revision: studio().getWorkbookRevision(value.id), userId: studio().currentUserId,
    selection: json(getSheetDrawingSelection(studio(), value.id, value.activeSheetId)), totals: timelineReportTotals(value), controlErrors,
    history: historyState(), commands: json(commands), notices: json(notices) }
}
async function release() {
  pending.splice(0).forEach(entry => entry.resolve())
  FSheetSlicer.prototype.getCanvasSourceMetadata = originalMetadata
  if (slot.value && originalExecute) slot.value.executeCommand = originalExecute
  originalExecute = undefined
  app?.unmount(); app = undefined; stopView?.(); stopView = undefined; slot.value?.dispose(); slot.value = undefined; await settled()
}
async function mount(options = {}) {
  await release(); commands.length = notices.length = 0; dark.value = options.dark ?? false; variant.value = options.variant ?? 'classic'
  // These settings and filter cases use the cached date/error records from the
  // manual-calculation fixture. Prevent initial formula work from replacing that baseline mid-edit.
  slot.value = new OfficeStudio({ workbook: options.model ?? timelineSettingsUiWorkbook(options),
    currentUserId: options.currentUserId ?? 'local-user', initialFormulaComputing: CalculationMode.NO_CALCULATION })
  preparePivotFixtureReports(model())
  originalExecute = studio().executeCommand
  view.value = toExcelWorkbookView(model())
  stopView = watch(() => slot.value?.editor.workbook.model, value => { if (value) view.value = toExcelWorkbookView(value) }, { flush: 'sync' })
  studio().events.addEvent('CommandExecuted', event => {
    const patch = event.params?.patch, range = event.params?.range, condition = event.params?.condition
    commands.push({ id: event.id, params: json(event.params ?? {}), patchKeys: patch ? Object.keys(patch) : [],
      clearedKeys: patch ? Object.keys(patch).filter(key => patch[key] === undefined) : [], rangeKeys: range ? Object.keys(range) : [], conditionKeys: condition ? Object.keys(condition) : [] })
  })
  app = createApp({ render: () => h(ConfigProvider, { theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm } }, {
    default: () => h(ExcelWorkbench, { modelValue: view.value, studio: slot.value, ribbonVariant: variant.value,
      canUndo: studio().editor.canUndo, canRedo: studio().editor.canRedo,
      'onUpdate:modelValue': value => studio().editor.replaceWorkbookFromView(value, 'en-US'),
      onUndo: () => book().undo(), onRedo: () => book().redo(), onNotify: value => notices.push(json(value)),
    }),
  }) }).use(studio().pinia).provide(WorkbenchDisplayKey, display)
  app.mount('#app'); await settled(); return state()
}
const readyFixture = { ids, mount, state, history: historyState,
  async selectChart(id) { setSheetDrawingSelection(studio(), unitId(), model().activeSheetId, [{ kind: 'chart', id }]); await settled(); return state() },
  async select(id = ids.primary) { const control = book().getTimeline(id).getModel(); setSheetDrawingSelection(studio(), unitId(), control.hostSheetId, [{ kind: 'timeline', id }]); await settled(); return state() },
  async clearSelection() { setSheetDrawingSelection(studio(), unitId(), model().activeSheetId, []); await settled(); return state() },
  async updateSettings(id, patch) { const accepted = await book().getTimeline(id).updateSettings(patch); await settled(); return { accepted, ...state() } },
  async setRange(id, range) { const accepted = await book().getTimeline(id).setDateRange(range); await settled(); return { accepted, ...state() } },
  async setCondition(id, condition) { const accepted = await originalExecute.call(studio(), 'sheet.command.set-timeline-date-condition', { unitId: unitId(), slicerId: id, condition }); await settled(); return { accepted, ...state() } },
  async bounds(id = ids.primary) { return book().getTimeline(id).getDateBounds() },
  async changeSource() { book().getSheetBySheetId(ids.source).getRange('F4').setValue(11); await settled(); return state() },
  async removeDateSource() { book().getSheetBySheetId(ids.source).getRange('E4:E14').setValues(Array.from({ length: 11 }, () => ['not a date'])); await settled(); return state() },
  async clearHistory() { studio().editor.history.clear(unitId()); await settled(); return state() },
  async switchUser(id = 'peer') { Object.defineProperty(studio(), 'currentUserId', { configurable: true, value: id }); await settled(); return state() },
  async switchSheet(id = ids.other) { book().setActiveSheet(id); view.value = toExcelWorkbookView(model()); await settled(); return state() },
  async appearance(value, layout = 'classic') { dark.value = value; variant.value = layout; await settled(); return state() },
  async undo() { book().undo(); await settled(); return state() }, async redo() { book().redo(); await settled(); return state() },
  async reopen() { return mount({ model: json(book().save()), currentUserId: studio().currentUserId, dark: dark.value, variant: variant.value }) },
  delay(kind, timelineId = ids.primary) {
    const owner = studio(), workbookId = unitId(), execute = originalExecute
    const wait = () => new Promise(resolve => pending.push({ kind, resolve }))
    if (kind === 'bounds') {
      FSheetSlicer.prototype.getCanvasSourceMetadata = async function(...args) {
        if (studio() === owner && this.getUnitId() === workbookId && this.getSubUnitId() === ids.host
          && this.getId() === timelineId && args[0] && !args[0].aborted) await wait()
        return originalMetadata.apply(this, args)
      }
      return
    }
    const commandId = commandIds[kind]
    if (!commandId) throw new Error(`Unknown timeline command gate: ${kind}`)
    // The panel owns the signal and matches receipts by the original input object.
    owner.executeCommand = function(id, params, ...rest) {
      const dispatch = () => execute.call(this, id, params, ...rest)
      if (id !== commandId || params?.unitId !== workbookId || params.slicerId !== timelineId || !params.signal) return dispatch()
      return wait().then(dispatch)
    }
  },
  pending(kind) { return pending.filter(entry => entry.kind === kind).length },
  async release(kind, index = 0) {
    const entry = pending.filter(entry => entry.kind === kind)[index], position = pending.indexOf(entry)
    if (position >= 0) pending.splice(position, 1)[0].resolve()
    await settled(); return state()
  },
  async dispose() { await release() },
}
await mount()
window.timelineSettingsFixture = readyFixture
