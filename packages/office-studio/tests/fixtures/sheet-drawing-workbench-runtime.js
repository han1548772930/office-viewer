import { createApp, h, nextTick, ref, shallowRef, watch } from 'vue'
import { ConfigProvider, theme } from 'antdv-next'
import { OfficeStudio } from '../../src/api/office-studio.ts'
import { FOffice } from '../../src/api/facade.ts'
import { getSheetDrawingSelection, setSheetDrawingSelection } from '../../src/api/sheet-drawing-selection.ts'
import { drawingAffineFromFrame, drawingAffinePoint } from '../../src/domain/drawing-affine.ts'
import { drawingGraph, drawingGroupFrame, drawingPaintOrder } from '../../src/features/drawing-groups/index.ts'
import { createSheetDrawingScene } from '../../src/features/sheet-drawings/sheet-drawing-host.ts'
import { sheetDrawingPaneLayouts } from '../../src/features/sheet-drawings/sheet-drawing-viewport.ts'
import { sheetDrawingControlPanes, sheetDrawingPointInPane } from '../../src/features/sheet-drawings/sheet-drawing-controls.ts'
import { sheetDrawingToolbarObstacle } from '../../src/components/spreadsheet/use-sheet-drawing-toolbar-obstacles.ts'
import { sheetDrawingKeyboardAllowed } from '../../src/features/sheet-drawings/sheet-drawing-keyboard.ts'
import { officeEmbedElementClientFrame } from '../../src/features/embedding/office-embed-client-point.ts'
import { sheetImageWithFrame } from '../../src/features/sheet-images/sheet-image-placement.ts'
import { shapeEditControls, shapeEditHandleId } from '../../src/features/sheet-shapes/shape-edit-handles.ts'
import { resolveSheetShapeConnection } from '../../src/features/sheet-shapes/sheet-shape-connectors.ts'
import { sheetClipboardObjectAxes } from '../../src/features/sheet-workbench/sheet-clipboard-object-geometry.ts'
import { chartPlotAreaHandlePoints } from '../../src/features/charts/chart-plot-area-interaction.ts'
import { sheetChartResizeHandleLayouts } from '../../src/features/sheet-workbench/sheet-chart-transformer.ts'
import { EChartsCanvasRenderer } from '../../src/features/charts/echarts-renderer.ts'
import { GRID_HEADER_WIDTH as W, GRID_HEADER_HEIGHT as H, SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout.ts'
import { toExcelWorkbookView } from '../../src/services/excelViewAdapter.ts'
import { WorkbenchDisplayKey } from '../../src/platform/workbench-display.ts'
import { slicerObjectLayouts } from '../../src/features/slicer/slicer-renderer.ts'
import { updateSlicerPresentation } from '../../src/features/slicer/slicer-engine.ts'
import ExcelWorkbench from '../../src/components/ExcelWorkbench.vue'
import { sheetDrawingWorkbook } from './sheet-drawing-model-fixture.js'
import { slicerDrawingControls, slicerDrawingWorkbook } from './slicer-drawing-model-fixture.js'
import { sheetImagePng } from './sheet-image-fixture.js'

const slot = shallowRef(), view = ref(), dark = ref(false), variant = ref('classic'), display = ref({ chrome: 'full', zoom: 100 })
watch([dark, slot], ([isDark, studio]) => studio?.toggleDarkMode(isDark), { immediate: true, flush: 'sync' })
const renderers = new Map(), commands = [], notices = [], originalRender = EChartsCanvasRenderer.prototype.render
const chartRenderCalls = new Map()
let canvasPaints = 0
document.addEventListener('office-canvas-rendered', () => { canvasPaints++ })
let app, stopView, resizeGate, peer
const json = value => JSON.parse(JSON.stringify(value))
const studio = () => slot.value, facade = () => FOffice.newAPI(studio()), book = () => facade().getActiveWorkbook(), sheet = () => book().getActiveSheet()
const model = () => studio().getWorkbookModel(book().getId()), scene = () => createSheetDrawingScene(model(), model().activeSheetId)
const selected = () => getSheetDrawingSelection(studio(), book().getId(), model().activeSheetId)
const refs = (kind, id) => ({ kind, id })
async function settled() { await nextTick(); await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))); await nextTick() }
EChartsCanvasRenderer.prototype.render = function(id, option, size, colors) {
  chartRenderCalls.set(id, (chartRenderCalls.get(id) ?? 0) + 1)
  const result = originalRender.call(this, id, option, size, colors); renderers.set(id, this); return result
}
function seed({ readonly = false, withSlicers = false, withShape = false, affine = true, scrollable = true } = {}) {
  const value = withSlicers ? slicerDrawingWorkbook({ affine, scrollable }) : sheetDrawingWorkbook(),
    source = value.sheets[0], axes = sheetClipboardObjectAxes(value, source)
  source.name = 'Drawings'; source.shapes = withShape ? [{ id: 'shape', sheetId: source.id,
    geometry: drawingAffineFromFrame({ left: 260, top: 360, width: 160, height: 100 }),
    source: { kind: 'preset', preset: 'roundRect' }, style: { fill: '#00aa66', line: '#003322' },
    text: { content: 'Retained shape', style: { fontSize: 12 } } }] : []
  source.images = source.images.map((image, index) => sheetImageWithFrame({ ...image, crop: undefined, flipX: false,
    resource: { ...image.resource, source: sheetImagePng, byteLength: 68, width: 1, height: 1 } },
    index === 0 ? { left: 60, top: 70, width: 120, height: 80 } : { left: 540, top: 90, width: 100, height: 80 }, axes, '2'))
  value.charts[0].position = { x: W + 240, y: H + 120 }; value.charts[0].size = { width: 260, height: 180 }
  value.charts[0].title = 'Affine chart'; value.charts[0].options = { titleStyle: { fontSize: 18, manualLayout: { left: 0.5, top: 0.07 } },
    plotArea: { left: 0.17, top: 0.28, width: 0.7, height: 0.55 } }
  for (const control of value.slicers ?? []) {
    const { width, height } = control.drawingGeometry ?? control.layout, matrix = control.drawingGeometry?.matrix ?? { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }
    updateSlicerPresentation(control, { anchorType: 'none', drawingGeometry: { width, height,
      matrix: { ...matrix, e: control.id === 's' ? 60 : 420, f: control.id === 's' ? 260 : 360 } } }, value)
  }
  for (const item of value.sheets) item.drawingState = undefined
  value.sheets.push({ ...json(source), id: 'other', name: 'Other', images: [], shapes: [], cells: {}, drawingState: undefined })
  if (readonly) source.worksheetProtection = { id: 'readonly', permissionId: 'readonly', unitType: 'worksheet', ownerUserId: 'peer',
    allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView' }
  return value
}
function historyState() {
  const id = book().getId(), history = studio().editor.history.units[id]
  return { undo: history?.undo.length ?? 0, redo: history?.redo.length ?? 0, dirty: studio().editor.history.isDirty(id) }
}
function state() {
  const value = model(), drawingScene = scene()
  // Content comparisons exclude the model's legacy dirty mirror. The actual
  // savepoint/dirty state is asserted independently below and in file tests.
  return { model: json({ ...value, modified: false }), selection: json(selected()), scene: json(drawingScene), order: json(drawingPaintOrder(drawingScene)),
    controls: json(slicerDrawingControls(value)), userId: studio().currentUserId,
    revision: studio().getWorkbookRevision(value.id), history: historyState(), commands: json(commands), notices: json(notices),
    paint: { canvas: canvasPaints, charts: Object.fromEntries([...renderers].map(([id, renderer]) => [id, {
      renders: chartRenderCalls.get(id) ?? 0, version: renderer.getImageFrame(id)?.sourceVersion,
    }])) } }
}
async function releasePeer() { peer?.app.unmount(); peer?.stopView(); peer?.studio.dispose(); peer?.host.remove(); peer = undefined; await settled() }
async function release() { await releasePeer(); resizeGate?.dispose(); resizeGate = undefined; app?.unmount(); app = undefined; stopView?.(); stopView = undefined; slot.value?.dispose(); slot.value = undefined; await settled() }
async function mount(options = {}) {
  await release(); commands.length = notices.length = 0; renderers.clear(); dark.value = false; variant.value = 'classic'; display.value = { chrome: 'full', zoom: 100 }
  chartRenderCalls.clear(); canvasPaints = 0
  slot.value = new OfficeStudio({ workbook: options.model ?? seed(options), currentUserId: options.currentUserId,
    bindServerIdentityOnFirstLogin: options.allowIdentityChange === true })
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
async function mountPeer() {
  await releasePeer()
  const value = seed(), peerStudio = new OfficeStudio({ workbook: value }), peerView = shallowRef(toExcelWorkbookView(value)),
    host = document.createElement('div'), peerDisplay = ref({ chrome: 'full', zoom: 100 })
  host.className = 'sheet-keyboard-peer'; host.style.cssText = 'position:fixed;right:0;bottom:0;width:620px;height:400px;z-index:10;display:flex;flex-direction:column'
  document.body.append(host)
  const peerApp = createApp({ render: () => h(ConfigProvider, {}, { default: () => h(ExcelWorkbench, {
    modelValue: peerView.value, studio: peerStudio, 'onUpdate:modelValue': next => peerStudio.editor.replaceWorkbookFromView(next, 'en-US'),
  }) }) }).use(peerStudio.pinia).provide(WorkbenchDisplayKey, peerDisplay),
    stopPeerView = watch(() => peerStudio.editor.workbook.model, next => { if (next) peerView.value = toExcelWorkbookView(next) }, { flush: 'sync' })
  peer = { app: peerApp, studio: peerStudio, stopView: stopPeerView, host }; peerApp.mount(host)
  setSheetDrawingSelection(peerStudio, value.id, value.activeSheetId, [{ kind: 'image', id: 'a' }])
  await settled()
}
function canvas() {
  const root = document.querySelector('[role="grid"][aria-label="工作表画布"]'), scroller = document.querySelector('.canvas-scroll'), rect = root.getBoundingClientRect()
  return { root, rect, geometry: new SpreadsheetGeometry(view.value.sheets.find(sheet => sheet.id === model().activeSheetId)),
    viewport: { width: rect.width, height: rect.height, zoom: display.value.zoom / 100, scrollLeft: scroller.scrollLeft, scrollTop: scroller.scrollTop } }
}
function visiblePoint(geometry, local, requested) {
  const { rect, viewport, geometry: grid } = canvas()
  for (const layout of sheetDrawingPaneLayouts(grid, viewport, geometry)) {
    if (requested && (requested.frozenX !== undefined && layout.frozenX !== requested.frozenX || requested.frozenY !== undefined && layout.frozenY !== requested.frozenY)) continue
    const point = drawingAffinePoint(layout.frame.matrix, local.x, local.y), clip = layout.clip
    if (sheetDrawingPointInPane(point, clip))
      return { x: rect.left + point.x, y: rect.top + point.y, pane: { frozenX: layout.frozenX, frozenY: layout.frozenY } }
  }
  throw new Error('Requested drawing point is clipped by every visible pane')
}
function point(kind, id, ratios = { x: 0.2, y: 0.2 }, requested) {
  const graph = drawingGraph(scene()), object = kind === 'group' ? graph.groups.get(id)?.frame : graph.objects.get(kind + ':' + id)?.geometry
  if (!object) throw new Error('No drawing owner')
  return visiblePoint(object, { x: ratios.x * object.width, y: ratios.y * object.height }, requested)
}
function authorPoint(kind, handle, requested) {
  const chart = model().charts.find(chart => chart.sheetId === model().activeSheetId), renderer = renderers.get(chart.id)
  if (!renderer) throw new Error('No native chart renderer')
  let local
  if (kind === 'title') {
    const target = renderer.getTitleTarget(chart.id, 'title')
    local = target?.polygons.map(polygon => ({ x: polygon.reduce((total, point) => total + point.x, 0) / polygon.length,
      y: polygon.reduce((total, point) => total + point.y, 0) / polygon.length })).find(point => renderer.getTitleHit(chart.id, point)?.kind === 'title')
  } else {
    const target = renderer.getPlotAreaTarget(chart.id)
    local = target ? chartPlotAreaHandlePoints(target).find(point => point.handle === handle) : undefined
  }
  if (!local) throw new Error('No authored native target')
  const object = scene().objects.find(object => object.ref.kind === 'chart' && object.ref.id === chart.id)
  return { ...visiblePoint(object.geometry, { x: local.x * object.geometry.width / chart.size.width,
    y: local.y * object.geometry.height / chart.size.height }, requested), local: json(local) }
}
function chartResizeControl(handle, requested) {
  const chart = model().charts.find(chart => chart.sheetId === model().activeSheetId),
    frame = scene().objects.find(object => object.ref.kind === 'chart' && object.ref.id === chart.id).geometry,
    { rect, viewport, geometry } = canvas()
  for (const pane of sheetDrawingPaneLayouts(geometry, viewport, frame, true)) {
    if (requested && (requested.frozenX !== undefined && pane.frozenX !== requested.frozenX
      || requested.frozenY !== undefined && pane.frozenY !== requested.frozenY)) continue
    const projection = { zoom: viewport.zoom * 100, headerWidth: geometry.headerWidth, headerHeight: geometry.headerHeight,
      scrollLeft: (pane.frozenX ? 0 : viewport.scrollLeft) + (pane.sheetOriginX ?? 0) * viewport.zoom,
      scrollTop: (pane.frozenY ? 0 : viewport.scrollTop) + (pane.sheetOriginY ?? 0) * viewport.zoom },
      control = sheetChartResizeHandleLayouts(chart, projection).find(value => value.handle === handle), clip = pane.clip
    if (control && control.center.x >= clip.x && control.center.y >= clip.y
      && control.center.x < clip.x + clip.width && control.center.y < clip.y + clip.height) {
      return { x: rect.left + control.center.x, y: rect.top + control.center.y, cursor: control.cursor,
        pane: { frozenX: pane.frozenX, frozenY: pane.frozenY }, zoom: viewport.zoom }
    }
  }
  throw new Error('Requested whole-chart handle is clipped by every visible pane')
}
function chartPointerPoint() {
  const chart = model().charts.find(chart => chart.sheetId === model().activeSheetId), renderer = renderers.get(chart.id),
    plot = renderer?.getPlotAreaTarget(chart.id)?.plot, frame = scene().objects.find(object => object.ref.kind === 'chart' && object.ref.id === chart.id).geometry
  if (!plot) throw new Error('No native chart plot')
  return visiblePoint(frame, { x: (plot.x + plot.width * .53) * frame.width / chart.size.width,
    y: (plot.y + plot.height * .61) * frame.height / chart.size.height })
}
function slicerControlPoint(id, kind, index = 0, requested, ratios = { x: 0.5, y: 0.5 }) {
  // Grouped drawings have no individual controls. Their pointer belongs to the
  // drawing layer, so keep the independent scene projection for that path.
  if (!selected().some(ref => ref.kind === 'group')) {
    const selector = kind === 'thumb' ? '[data-slicer-control="scroll"] [role="slider"]'
      : kind === 'scrollbar' ? '[data-slicer-control="scroll"]'
        : `[data-slicer-control="${kind}"]${kind === 'item' || kind === 'period' ? `[data-slicer-index="${index}"]` : ''}`
    const controls = canvas().root.querySelectorAll(`[data-slicer-id="${id}"] ${selector}`)
    for (const control of controls) {
      const rect = control.getBoundingClientRect()
      const matrix = new DOMMatrixReadOnly(getComputedStyle(control.closest('.slicer-object-controls')).transform)
      // A frozen split may clip the center in both projected copies.
      const candidates = controls.length > 1 && kind === 'item'
        ? [ratios, ...[.25, .75, .1, .9].flatMap(x => [.5, .2, .8].map(y => ({ x, y })))] : [ratios]
      for (const ratio of candidates) {
        const dx = (ratio.x - .5) * control.offsetWidth, dy = (ratio.y - .5) * control.offsetHeight
        const x = rect.left + rect.width / 2 + matrix.a * dx + matrix.c * dy
        const y = rect.top + rect.height / 2 + matrix.b * dx + matrix.d * dy
        if (control.contains(document.elementFromPoint(x, y))) return { x, y }
      }
    }
    throw new Error(`No visible slicer control for ${id}/${kind}/${index} across ${controls.length} pane copies`)
  }
  const { geometry } = canvas(), layout = slicerObjectLayouts(geometry, slicerDrawingControls(model()), model().date1904 ?? false).find(layout => layout.id === id)
  if (!layout) throw new Error('No native slicer layout')
  const target = kind === 'item' ? layout.items.find(item => item.index === index)?.rect
    : kind === 'period' ? layout.periods.find(item => item.period.key === index)?.rect ?? layout.periods[index]?.rect
    : kind === 'thumb' ? layout.scrollThumb : layout[kind]
  if (!target) throw new Error('No requested slicer control')
  const local = { x: target.x - layout.rect.x + target.width * ratios.x, y: target.y - layout.rect.y + target.height * ratios.y }
  return { ...visiblePoint(layout.geometry, local, requested), local, maxScrollOffset: layout.maxScrollOffset, scrollOffset: layout.scrollOffset }
}
function toolbarObstacles() {
  const { root } = canvas(), host = officeEmbedElementClientFrame(root)
  return [...root.querySelectorAll('.sheet-image-float-menu, .sheet-drawing-float-menu')].flatMap(element => {
    const style = getComputedStyle(element)
    if (!element.getClientRects().length || style.display === 'none' || style.visibility === 'hidden') return []
    const obstacle = sheetDrawingToolbarObstacle(host, officeEmbedElementClientFrame(element))
    return obstacle ? [obstacle] : []
  })
}
function drawingControl(handle, requested) {
  const graph = drawingGraph(scene()), selection = selected(), frames = selection.map(ref => ref.kind === 'group'
    ? graph.groups.get(ref.id).frame : graph.objects.get(ref.kind + ':' + ref.id).geometry),
    frame = frames.length === 1 ? frames[0] : drawingGroupFrame(frames), { geometry, viewport, rect } = canvas(),
    selectedShape = selection.length === 1 && selection[0].kind === 'shape' ? model().sheets.find(sheet => sheet.id === model().activeSheetId).shapes.find(shape => shape.id === selection[0].id) : undefined,
    shapes = model().sheets.find(sheet => sheet.id === model().activeSheetId).shapes ?? [],
    obstacles = selectedShape ? sheetDrawingPaneLayouts(geometry, viewport, frame, true).flatMap(pane => shapeEditControls({ ...selectedShape, geometry: frame }, { shapes }).flatMap(control => {
      const point = { x: geometry.headerWidth + (control.world.x - geometry.sheetOriginX) * viewport.zoom - (pane.frozenX ? 0 : viewport.scrollLeft),
        y: geometry.headerHeight + (control.world.y - geometry.sheetOriginY) * viewport.zoom - (pane.frozenY ? 0 : viewport.scrollTop) }
      return sheetDrawingPointInPane(point, pane.clip) ? [{ ...point, radius: 7 }] : []
    })) : []
  obstacles.push(...toolbarObstacles())
  for (const pane of sheetDrawingControlPanes(geometry, viewport, frame, { obstacles })) {
    if (requested && (requested.frozenX !== undefined && pane.frozenX !== requested.frozenX
      || requested.frozenY !== undefined && pane.frozenY !== requested.frozenY)) continue
    const rotation = pane.controls.rotation, control = handle === 'rotate' ? rotation && { center: rotation.controlCenter, cursor: 'move', width: 18, height: 18, radius: 9, angle: pane.controls.angle }
      : pane.controls.resize.find(control => control.handle === handle)
    if (control && sheetDrawingPointInPane(control.center, pane.clip)) return { x: rect.left + control.center.x, y: rect.top + control.center.y,
      local: control.center, cursor: control.cursor, width: control.width, height: control.height, radius: control.radius, angle: control.angle,
      zoom: viewport.zoom, pane: { frozenX: pane.frozenX, frozenY: pane.frozenY }, clip: pane.clip,
      side: rotation?.side, adjusted: rotation?.adjusted, outline: pane.controls.outline }
  }
  throw new Error('No visible drawing control in the requested pane')
}
const drawingFixture = { mount, state, history: historyState, point, authorPoint, chartResizeControl, chartPointerPoint, slicerControlPoint,
  toolbarObstacles, keyboardAllowed: sheetDrawingKeyboardAllowed, mountPeer, releasePeer,
  peerSelection() { const value = peer.studio.getWorkbookModel(peer.studio.activeWorkbookId); return getSheetDrawingSelection(peer.studio, value.id, value.activeSheetId) },
  peerState() {
    const value = peer.studio.getWorkbookModel(peer.studio.activeWorkbookId), history = peer.studio.editor.history.units[value.id]
    return { model: json({ ...value, modified: false }), selection: json(getSheetDrawingSelection(peer.studio, value.id, value.activeSheetId)),
      history: { undo: history?.undo.length ?? 0, redo: history?.redo.length ?? 0 } }
  },
  chartBitmap() { const chart = model().charts.find(chart => chart.sheetId === model().activeSheetId); return renderers.get(chart.id)?.getImageFrame(chart.id)?.source.toDataURL('image/png') },
  screenshot(range = 'C5:G18') { return sheet().getRange(range).getScreenshot() },
  armChartResizeGate(kind) {
    resizeGate?.dispose()
    resizeGate = studio().events.addEvent('BeforeCommandExecute', event => {
      if (event.id !== 'sheet.command.update-chart') return
      if (kind === 'veto') event.cancel = true
      if (kind === 'reentry') studio().commitWorkbook(book().getId(), 'concurrent fixture edit', value => { value.sheets[0].name = 'Concurrent' })
    })
  },
  async revokeChartEdit() {
    // The worksheet owner protects it before the first server principal is bound.
    const ownerUserId = studio().currentUserId
    studio().commitWorkbook(book().getId(), 'fixture permission', value => {
      value.sheets[0].worksheetProtection = { id: 'revoked', permissionId: 'revoked', unitType: 'worksheet', ownerUserId,
        allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView' }
    })
    if (!studio().bindAuthenticatedServerIdentity('viewer')) throw new Error('Unable to switch to the read-only fixture principal')
    await settled()
    return state()
  },
  async overlapChartResizeHandle(handle) {
    studio().commitWorkbook(book().getId(), 'fixture overlap resize', value => {
      const source = value.sheets.find(sheet => sheet.id === value.activeSheetId), chart = value.charts.find(chart => chart.sheetId === source.id),
        frame = scene().objects.find(object => object.ref.kind === 'chart' && object.ref.id === chart.id).geometry,
        target = drawingAffinePoint(frame.matrix, frame.width * (handle.includes('w') ? 0 : handle.includes('e') ? 1 : .5),
          frame.height * (handle.includes('n') ? 0 : handle.includes('s') ? 1 : .5))
      source.images[0] = sheetImageWithFrame(source.images[0], { left: target.x - 45, top: target.y - 35, width: 90, height: 70 },
        sheetClipboardObjectAxes(value, source), '2')
    })
    sheet().arrangeDrawings([refs('image', 'a')], 'front'); await settled(); return state()
  },
  shapeControlPoint(id, controlId) {
    const current = state(), shapes = current.model.sheets[0].shapes.map(shape => ({ ...shape,
      geometry: current.scene.objects.find(owner => owner.ref.kind === 'shape' && owner.ref.id === shape.id).geometry })),
      shape = shapes.find(shape => shape.id === id),
      control = shapeEditControls(shape, { shapes }).find(control => shapeEditHandleId(control.handle) === controlId)
    return point('shape', id, { x: control.local.x / shape.geometry.width, y: control.local.y / shape.geometry.height })
  },
  shapeConnectionPoint(id, connectionIndex) {
    const shapes = model().sheets[0].shapes, shape = shapes.find(shape => shape.id === id),
      site = resolveSheetShapeConnection(shape, connectionIndex, { shapes })
    return point('shape', id, { x: (site.x - shape.geometry.matrix.e) / shape.geometry.width,
      y: (site.y - shape.geometry.matrix.f) / shape.geometry.height })
  },
  async presentation(id, patch, context) { await (book().getSlicer(id) ?? book().getTimeline(id)).updatePresentation(patch, context); await settled(); return state() },
  async filter(id, items, context) { await book().getSlicer(id).setItems(items, context); await settled(); return state() },
  async switchUser(userId) { return mount({ model: json(book().save()), currentUserId: userId }) },
  async select(selection) { setSheetDrawingSelection(studio(), book().getId(), model().activeSheetId, selection); await settled(); return state() },
  async transform(selection, delta) { sheet().transformDrawings(selection, { delta }); await settled(); return state() },
  async arrange(selection, type) { sheet().arrangeDrawings(selection, type); await settled(); return state() },
  async freeze(rows, columns) { sheet().setFreeze({ rows, columns }); await settled(); return state() },
  async switchSheet(id) { book().setActiveSheet(id); await settled(); return state() },
  async zoom(value) { display.value = { ...display.value, zoom: value }; await settled(); return state() },
  async previewChartMove(point, pointerId) {
    // Native drawing movement is captured by the shared Canvas owner.
    canvas().root.dispatchEvent(new PointerEvent('pointermove', { pointerId, clientX: point.x, clientY: point.y, buttons: 1, bubbles: true }))
    await nextTick()
    // Observe the same frame queued by the production Canvas move handler.
    return new Promise(resolve => requestAnimationFrame(() => resolve(state())))
  },
  async appearance(value, layout) { dark.value = value; variant.value = layout; await settled(); return state() },
  async scroll(left, top) { const scroller = document.querySelector('.canvas-scroll'); scroller.scrollLeft = left; scroller.scrollTop = top; await settled(); return state() },
  async overlapImage() { studio().commitWorkbook(book().getId(), 'fixture overlap', value => {
    const source = value.sheets.find(sheet => sheet.id === value.activeSheetId), chart = value.charts.find(chart => chart.sheetId === source.id)
    source.images[0] = sheetImageWithFrame(source.images[0], { left: chart.position.x - W + 50, top: chart.position.y - H + 40, width: 100, height: 80 }, sheetClipboardObjectAxes(value, source), '2')
  }); sheet().arrangeDrawings([refs('image', 'a')], 'front'); await settled(); return state() },
  control: drawingControl,
  async imageRatio(id, keepRatio) { await studio().executeCommand('sheet.command.set-sheet-image', { unitId: book().getId(), sheetId: model().activeSheetId, imageId: id, patch: { keepRatio } }); await settled(); return state() },
  async undo() { book().undo(); await settled(); return state() }, async redo() { book().redo(); await settled(); return state() },
  async markSaved() { studio().editor.history.markSaved(book().getId()); await settled(); return state() },
  async reopen() { return mount({ model: json(book().save()), currentUserId: studio().currentUserId }) },
  async dispose() { await release(); renderers.clear(); EChartsCanvasRenderer.prototype.render = originalRender },
}
await mount({ withSlicers: new URLSearchParams(location.search).has('slicers') })
window.sheetDrawingFixture = drawingFixture
