import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { createApp, h, nextTick, ref, shallowRef, watch } from 'vue'
import { ConfigProvider, theme } from 'antdv-next'
import { OfficeStudio } from '../../src/api/office-studio.ts'
import { FOffice } from '../../src/api/facade.ts'
import { WorkbenchDisplayKey } from '../../src/platform/workbench-display.ts'
import { toExcelWorkbookView } from '../../src/services/excelViewAdapter.ts'
import { SpreadsheetGeometry, GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH } from '../../src/rendering/spreadsheet/layout.ts'
import { createSpreadsheetScene } from '../../src/rendering/spreadsheet/scene.ts'
import { readSparklineGroups } from '../../src/features/sparkline/sparkline-model.ts'
import { parseSparklineReference } from '../../src/features/sparkline/sparkline-reference.ts'
import { canViewProtectedRanges, canViewWorksheetProtection, createSheetRangeProtectionRule } from '../../src/features/sheet-protection/range-protection.ts'
import ExcelWorkbench from '../../src/components/ExcelWorkbench.vue'
import SparklinePanel from '../../src/components/spreadsheet/SparklinePanel.vue'
import { sparklineCell, sparklineJson as json, sparklineWorkbook } from './sparkline-workbench-fixture.js'

// The separately controlled production panel can retain old input callbacks without mocking commands.
const slot = shallowRef(), view = ref(), dark = ref(false), variant = ref('classic'), display = ref({ chrome: 'full', zoom: 100 })
watch([dark, slot], ([isDark, studio]) => studio?.toggleDarkMode(isDark), { immediate: true, flush: 'sync' })
const controlled = ref({ open: false, workbookId: 'sparkline-book', sheetId: 'data', ranges: ['G1'] })
const commands = [], notices = [], panelEvents = [], callbacks = new Map()
let app, stopView
const studio = () => slot.value, book = () => FOffice.newAPI(studio()).getWorkbook(controlled.value.workbookId)
const model = () => studio().getWorkbookModel(book().getId()), sheet = () => book().getSheetBySheetId(model().activeSheetId)
async function settled() { await nextTick(); await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))); await nextTick() }
function canvas() {
  const root = document.querySelector('[role=grid][aria-label=工作表画布]'), scroller = document.querySelector('.canvas-scroll')
  if (!root || !scroller) throw new Error('No production Canvas host')
  const rect = root.getBoundingClientRect(), source = view.value.sheets.find(candidate => candidate.id === model().activeSheetId)
  return { root, rect, geometry: new SpreadsheetGeometry(source), viewport: { width: rect.width, height: rect.height,
    zoom: display.value.zoom / 100, scrollLeft: scroller.scrollLeft, scrollTop: scroller.scrollTop } }
}
function sourceReadable(source, range) {
  const original = model().sheets.find(candidate => candidate.id === source.id)
  return Boolean(original && canViewWorksheetProtection(original, studio().currentUserId) && canViewProtectedRanges(original, [range], studio().currentUserId))
}
function historyState() {
  const id = book().getId(), history = studio().editor.history.units[id]
  return { undo: history?.undo.length ?? 0, redo: history?.redo.length ?? 0, generation: history?.generation,
    dirty: studio().editor.history.isDirty(id) }
}
function state() {
  const value = model()
  return { model: json(value), groups: json(readSparklineGroups(value.sheets.find(source => source.id === value.activeSheetId))),
    history: historyState(), revision: studio().getWorkbookRevision(value.id),
    commands: json(commands), notices: json(notices), panelEvents: json(panelEvents), userId: studio().currentUserId }
}
function scene() {
  const grid = canvas()
  return createSpreadsheetScene(grid.geometry, grid.viewport, { activeCell: 'G1', selectedCells: [],
    sparklineContext: { sheets: view.value.sheets, canReadSource: sourceReadable } })
}
async function waitForPaint(address) {
  const { range } = parseSparklineReference(address), grid = canvas()
  await grid.root.__vueParentComponent.exposed.prepareScreenshot(range)
  await settled()
}
function seed(options) {
  const value = sparklineWorkbook(options), host = value.sheets[0]
  if (options.protectedMember) host.rangeProtectionRules = [createSheetRangeProtectionRule({ id: 'peer-member', permissionId: 'peer-member',
    editState: 'onlyMe', viewState: options.memberUnreadable ? 'noOneElseCanView' : 'othersCanView' },
    [parseSparklineReference('G2').range], 'peer')]
  return value
}
async function release() { app?.unmount(); app = undefined; stopView?.(); stopView = undefined; slot.value?.dispose(); slot.value = undefined; await settled() }
async function mount(options = {}) {
  await release(); commands.length = notices.length = panelEvents.length = 0
  dark.value = options.dark ?? false; variant.value = options.variant ?? 'classic'; display.value = { chrome: 'full', zoom: 100 }
  const value = options.model ?? seed(options)
  controlled.value = { open: false, workbookId: value.id, sheetId: 'data', ranges: ['G1'] }
  slot.value = new OfficeStudio({ workbook: value, currentUserId: options.currentUserId ?? 'local-user' }); view.value = toExcelWorkbookView(model())
  stopView = watch(() => slot.value?.editor.workbook.model, value => { if (value) view.value = toExcelWorkbookView(value) }, { flush: 'sync' })
  studio().events.addEvent('CommandExecuted', event => commands.push({ id: event.id, params: json(event.params ?? {}) }))
  app = createApp({ render: () => h(ConfigProvider, { theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm } }, {
    default: () => h('div', { class: 'sparkline-fixture-host' }, [
      h('div', { class: 'sparkline-fixture-editor' }, [h(ExcelWorkbench, { modelValue: view.value, studio: slot.value,
        ribbonVariant: variant.value, canUndo: studio().editor.canUndo, canRedo: studio().editor.canRedo,
        'onUpdate:modelValue': value => studio().editor.replaceWorkbookFromView(value, 'en-US'),
        onUndo: () => book().undo(), onRedo: () => book().redo(), onNotify: value => notices.push(json(value)) })]),
      h(SparklinePanel, { open: controlled.value.open, studio: slot.value, workbookId: controlled.value.workbookId,
        sheetId: controlled.value.sheetId, targetRange: controlled.value.ranges.join('; '), targetRanges: controlled.value.ranges,
        'onUpdate:open': value => { controlled.value = { ...controlled.value, open: value }; panelEvents.push(['open', value]) },
        onApplied: () => panelEvents.push(['applied']), onClosed: owner => panelEvents.push(['closed', owner?.target ?? null]) }),
    ]),
  }) }).use(studio().pinia).provide(WorkbenchDisplayKey, display)
  app.mount('#app'); await settled(); return state()
}
function cellRect(address) {
  const { range } = parseSparklineReference(address), grid = canvas()
  return { ...grid.geometry.cellRect(range.startRow, range.startCol, grid.viewport), left: grid.rect.left, top: grid.rect.top }
}
function point(address, kind = 'cell') {
  const rect = cellRect(address)
  return { x: rect.left + (kind === 'row' ? GRID_HEADER_WIDTH / 2 : rect.x + rect.width / 2),
    y: rect.top + (kind === 'column' ? GRID_HEADER_HEIGHT / 2 : rect.y + rect.height / 2) }
}
function pixels(address) {
  const grid = canvas(), rect = cellRect(address), surface = grid.root.querySelector('.canvas-surface canvas'), context = surface?.getContext('2d')
  if (!context) throw new Error('Expected the real Canvas2D fallback')
  const size = surface.getBoundingClientRect(), scaleX = surface.width / size.width, scaleY = surface.height / size.height
  const data = context.getImageData(Math.floor((rect.x + 4) * scaleX), Math.floor((rect.y + 4) * scaleY),
    Math.max(1, Math.floor((rect.width - 8) * scaleX)), Math.max(1, Math.floor((rect.height - 8) * scaleY))).data
  let hash = 2166136261
  for (const byte of data) hash = Math.imul(hash ^ byte, 16777619)
  return { hash: hash >>> 0, bytes: data.length }
}
function captureCallback(label, key = 'onUpdate:value') {
  const element = document.querySelector(`[aria-label="${label}"]`)
  for (let component = element?.__vueParentComponent; component; component = component.parent) {
    const props = component.vnode.props ?? {}, callback = props[key]
    if (props['aria-label'] === label && typeof callback === 'function') {
      const id = `callback-${callbacks.size + 1}`; callbacks.set(id, callback); return id
    }
  }
  throw new Error('No production input callback found')
}
function captureAfterClose() {
  let callback
  function visit(node) {
    if (!node || typeof node !== 'object') return
    if (Array.isArray(node)) { node.forEach(visit); return }
    const props = node.props ?? {}, candidate = props.closable?.afterClose ?? props.afterClose ?? props['after-close']
    if (typeof candidate === 'function' && typeof props.onCancel === 'function') callback = candidate
    if (node.component) visit(node.component.subTree)
    if (Array.isArray(node.children)) node.children.forEach(visit)
  }
  visit(app?._instance?.subTree)
  if (!callback) throw new Error('No production Modal close callback found')
  const id = `callback-${callbacks.size + 1}`; callbacks.set(id, callback); return id
}
const readyFixture = { state, history: historyState, scene, mount, point, pixels, waitForPaint, captureCallback, captureAfterClose,
  async callback(id, value) { const callback = callbacks.get(id); if (!callback) throw new Error('No retained callback'); callback(value); await settled(); return state() },
  async openGroupSettings(input) { const result = book().openSparklinePanel(input); await settled(); return result },
  async openPanel(ranges = ['G1']) { controlled.value = { open: true, workbookId: model().id, sheetId: model().activeSheetId, ranges: [...ranges] }; await settled(); return state() },
  async select(ranges) { sheet().setActiveRangeList(ranges.map(range => sheet().getRange(range))); await settled(); return state() },
  async selectAxis(kind) {
    const current = model().sheets.find(candidate => candidate.id === model().activeSheetId)
    const range = kind === 'row' ? { startRow: 0, endRow: 0, startCol: 0, endCol: current.columnCount - 1, rangeType: 1 }
      : { startRow: 0, endRow: current.rowCount - 1, startCol: 6, endCol: 6, rangeType: 2 }
    studio().setSelections(model().id, current.id, [range], { primary: { row: 0, column: 6 } })
    await settled(); return state()
  },
  async mutate(request) { sheet().applySparklineMutation(request); await settled(); return state() },
  async editCell(address, value, id = 'data') { book().getSheetBySheetId(id).getRange(address).setValue(value); await settled(); return state() },
  async switchSheet(id) { book().setActiveSheet(id); await settled(); return state() },
  async switchUser(userId) { return mount({ model: json(book().save()), currentUserId: userId }) },
  async clearHistory() { studio().editor.history.clear(book().getId()); await settled(); return state() },
  async appearance(value, layout = variant.value) { dark.value = value; variant.value = layout; await settled(); return state() },
  async zoom(value) { display.value = { ...display.value, zoom: value }; await settled(); return state() },
  async scroll(left, top) { const scroll = canvas().root.querySelector('.canvas-scroll') ?? document.querySelector('.canvas-scroll');
    scroll.scrollLeft = left; scroll.scrollTop = top; await settled(); return state() },
  async undo() { book().undo(); await settled(); return state() }, async redo() { book().redo(); await settled(); return state() },
  async reopen() { return mount({ model: json(book().save()), currentUserId: studio().currentUserId, dark: dark.value, variant: variant.value }) },
  async dispose() { await release(); callbacks.clear() },
}
await mount()
window.sparklineFixture = readyFixture
