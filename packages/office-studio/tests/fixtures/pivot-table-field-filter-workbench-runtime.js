import { createApp, h, nextTick, ref, shallowRef, watch } from 'vue'
import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { ConfigProvider, theme } from 'antdv-next'
import { OfficeStudio, FOffice, FPivotTable } from '../../src/index.ts'
import { toExcelWorkbookView } from '../../src/services/excelViewAdapter.ts'
import { WorkbenchDisplayKey } from '../../src/platform/workbench-display.ts'
import { OfficeDirectionKey } from '../../src/i18n/office-i18n.ts'
import ExcelWorkbench from '../../src/components/ExcelWorkbench.vue'
import { pivotChartFieldButtonsIds as ids, pivotChartFieldButtonsWorkbook } from './pivot-chart-field-buttons-fixture.js'
import { pivotValuesUiWorkbook } from './pivot-values-ui-fixture.js'
import { gatePivotOwnerRead, gatePivotPanelRead, gatePivotStudioCommands } from './pivot-panel-browser-gates.js'

// Production Ribbon -> ExcelWorkbench -> PivotTablePanel; no duplicate hand-mounted panel.
// Reuses the real sparse source and typed/grouped models. Gates resume the real owner or command.
const slot = shallowRef(), view = ref(), dark = ref(false), direction = ref('ltr'), variant = ref('classic'), display = ref({ chrome: 'full', zoom: 100 })
watch([dark, slot], ([isDark, studio]) => studio?.toggleDarkMode(isDark), { immediate: true, flush: 'sync' })
const commands = [], notices = [], pendingMembers = [], pendingEdits = []
const editCommands = { 'sheet.command.set-pivot-date-filter': 'date', 'sheet.command.set-pivot-label-condition-filter': 'label',
  'sheet.command.set-pivot-value-filter': 'value', 'sheet.command.set-pivot-number-group': 'numberGroup',
  'sheet.command.set-pivot-date-group-type': 'dateGroup', 'sheet.command.set-pivot-manual-groups': 'manualGroup',
  'sheet.command.set-pivot-values-position': 'values' }
let app, stopView, pivotId = ids.primary, restoreMembers, restoreEditsGate
const json = value => value === undefined ? undefined : JSON.parse(JSON.stringify(value))
const studio = () => slot.value, book = () => FOffice.newAPI(studio()).getActiveWorkbook(), model = () => studio().getWorkbookModel(book().getId())
const pivot = (id = pivotId) => book().getPivotTables().find(value => value.getPivotTableId() === id)
const field = (name, id = pivotId) => model().pivotTables.find(value => value.id === id).fields.find(value => value.name === name)
async function settled() { await nextTick(); await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))); await nextTick() }
function state() {
  const value = model(), history = studio().editor.history.units[value.id]; let data, linkedData
  try { data = pivot().getData() } catch { data = undefined }
  try { linkedData = book().getPivotChartById(ids.linked).getData() } catch { linkedData = undefined }
  return { model: json(value), pivotId, data: json(data), linkedData: json(linkedData), revision: studio().getWorkbookRevision(value.id),
    activeSheetId: value.activeSheetId, selection: json(studio().getSelectionState(value.id, value.activeSheetId)),
    navigation: studio().workbenchNavigationGeneration,
    generation: studio().editor.history.captureSavepoint(value.id).generation, userId: studio().currentUserId,
    history: { undo: history?.undo.length ?? 0, redo: history?.redo.length ?? 0, dirty: studio().editor.history.isDirty(value.id) },
    commands: json(commands), notices: json(notices) }
}
function restoreEdits() { restoreEditsGate?.(); restoreEditsGate = undefined }
function restoreMethods() { restoreMembers?.(); restoreMembers = undefined; restoreEdits() }
async function release() {
  restoreMethods(); pendingMembers.splice(0).forEach(gate => gate.resolve()); pendingEdits.splice(0).forEach(gate => gate.resolve())
  app?.unmount(); app = undefined; stopView?.(); stopView = undefined; slot.value?.dispose(); slot.value = undefined; await settled()
}
async function mount(options = {}) {
  await release(); commands.length = notices.length = 0; dark.value = options.dark ?? false; direction.value = options.direction ?? 'ltr'
  display.value = { chrome: 'full', zoom: options.zoom ?? 100 }; variant.value = options.variant ?? 'classic'; pivotId = options.pivotId ?? ids.primary
  slot.value = new OfficeStudio({ workbook: options.model ?? (options.valuesUi ? pivotValuesUiWorkbook(options) : pivotChartFieldButtonsWorkbook(options)), currentUserId: options.currentUserId ?? 'local-user' })
  view.value = toExcelWorkbookView(model()); stopView = watch(() => slot.value?.editor.workbook.model, value => { if (value) view.value = toExcelWorkbookView(value) }, { flush: 'sync' })
  studio().events.addEvent('CommandExecuted', event => commands.push({ id: event.id, params: json(event.params ?? {}) }))
  app = createApp({ render: () => h(ConfigProvider, { direction: direction.value, theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm } }, {
    default: () => h(ExcelWorkbench, { modelValue: view.value, studio: slot.value, ribbonVariant: variant.value,
      canUndo: studio().editor.canUndo, canRedo: studio().editor.canRedo,
      'onUpdate:modelValue': value => studio().editor.replaceWorkbookFromView(value, 'en-US'),
      onUndo: () => book().undo(), onRedo: () => book().redo(), onNotify: value => notices.push(json(value)) }),
  }) }).use(studio().pinia).provide(WorkbenchDisplayKey, display).provide(OfficeDirectionKey, direction)
  app.mount('#app'); await settled(); return state()
}
await mount()
window.pivotTableFieldFilterFixture = { ids, mount, state,
  async activate(address = 'A25', sheetId = ids.host) { book().setActiveSheet(sheetId); book().getActiveSheet().getRange(address).activate(); await settled(); return state() },
  async dateGroup(type = 'year') { await studio().executeCommand('sheet.command.set-pivot-date-group-type', {
    unitId: model().id, pivotTableId: pivotId, fieldId: field('Date').id, type }); await settled(); return state() },
  field(name, id = pivotId) { return json(field(name, id)) },
  async selected(id = ids.primary) { pivotId = id; await settled(); return state() },
  async changeSource(value = 11) { book().getSheetBySheetId(ids.source).getRange('E4').setValue(value); await settled(); return state() },
  async sourceCell(address, value) { book().getSheetBySheetId(ids.source).getRange(address).setValue(value); await settled(); return state() },
  async switchSheet(id = ids.other) { book().setActiveSheet(id); view.value = toExcelWorkbookView(model()); await settled(); return state() },
  async changeUser(userId = 'peer') { Object.defineProperty(studio(), 'currentUserId', { value: userId, configurable: true }); await settled(); return state() },
  async clearHistory() { studio().editor.history.clear(book().getId()); await settled(); return state() },
  async setOptions(options) { await pivot().setOptions(options); await settled(); return state() },
  async valuesPosition(position, index = -1) { await pivot().updateValuePosition(position, index); await settled(); return state() },
  async manual(name, keys, partialKeys, isAll = false) { await pivot().setLabelManualFilter(field(name).id, keys, isAll, {}, partialKeys); await settled(); return state() },
  async dateFilter(filter) { await pivot().setDateFilter(field('Date').id, filter); await settled(); return state() },
  async labelCondition(filter, name = 'Region') { await pivot().setLabelConditionFilter(field(name).id, filter); await settled(); return state() },
  async fieldSetting(name, settings) { await pivot().setFieldSetting(field(name).id, settings); await settled(); return state() },
  async multipleFilters(name = 'Region', condition = 'label') {
    await pivot().setOptions({ allowMultipleFilters: true }); await pivot().setLabelManualFilter(field(name).id, [name === 'Date' ? '2026-02-02' : 'South'])
    if (name !== 'Date' || condition === 'label') await pivot().setLabelConditionFilter(field(name).id, { operator: 'captionContains', expected: name === 'Date' ? '2026-' : 'South' })
    if (name === 'Date' && condition === 'date') await pivot().setDateFilter(field(name).id, { operator: 'dateEqual', expected: 46055 })
    else if (name !== 'Date') await pivot().setValueFilter(field(name).id, { operator: 'valueGreaterThanOrEqual', expected: 50, valueFieldId: field('Amount').id })
    await settled(); return state()
  },
  async appearance(value, layout = 'classic') { dark.value = value; variant.value = layout; await settled(); return state() },
  async undo() { book().undo(); await settled(); return state() }, async redo() { book().redo(); await settled(); return state() },
  async reopen() { return mount({ model: json(book().save()), currentUserId: studio().currentUserId, dark: dark.value, direction: direction.value,
    zoom: display.value.zoom, variant: variant.value, pivotId }) },
  delayMembers() { restoreMembers?.(); restoreMembers = gatePivotPanelRead('getFieldItems', pendingMembers, 'members') },
  delayCanvasMembers() {
    restoreMembers?.()
    let component = document.querySelector('[data-pivot-control="filter"]')?.__vueParentComponent
    while (component && component.type.__name !== 'ExcelWorkbench') component = component.parent
    if (!component) throw new Error('Missing mounted workbook for the Canvas filter')
    // Canvas filters create a separate owner on click, before the dialog mounts.
    let restore
    const stop = watch(() => component.setupState.pivotFilterSession?.owner, owner => {
      if (owner && !restore) restore = gatePivotOwnerRead(owner, 'getFieldItems', pendingMembers, 'members')
    }, { flush: 'sync' })
    restoreMembers = () => { stop(); restore?.() }
  },
  pendingMembers() { return pendingMembers.map(({ pivotId, fieldId }) => ({ pivotId, fieldId })) },
  async releaseMember(index = 0, restore = true) { if (restore) { restoreMembers?.(); restoreMembers = undefined }; pendingMembers.splice(index, 1)[0]?.resolve(); await settled(); return state() },
  delayEdits(kinds = ['manual', 'date', 'label', 'sort', 'clearSort', 'clear']) {
    restoreEdits()
    restoreEditsGate = gatePivotStudioCommands(studio(), (id, input) => {
      const kind = id === 'sheet.command.set-pivot-filter' ? input.clearAllFilters ? 'clear' : 'manual'
        : id === 'sheet.command.set-pivot-label-sort' ? input.direction === null ? 'clearSort' : 'sort' : editCommands[id]
      return kinds.includes(kind) ? kind : undefined
    }, pendingEdits)
  },
  pendingEdits() { return pendingEdits.map(({ kind, pivotId, fieldId }) => ({ kind, pivotId, fieldId })) },
  async releaseEdit(index = 0, restore = true) { if (restore) restoreEdits(); pendingEdits.splice(index, 1)[0]?.resolve(); await settled(); return state() },
  async dispose() { await release() },
}
