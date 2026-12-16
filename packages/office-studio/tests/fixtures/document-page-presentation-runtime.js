import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import '../../src/style.css'
import { createApp, h, nextTick, ref, shallowRef } from 'vue'
import { ConfigProvider, theme } from 'antdv-next'
import { OfficeStudio } from '../../src/api/office-studio.ts'
import { FOffice, FDocument } from '../../src/api/facade.ts'
import { createBlankDocument } from '../../src/domain/model.ts'
import { createOfficeI18n } from '../../src/i18n/office-i18n.ts'
import { createParagraph } from '../../src/features/document/model/document-model.ts'
import { sceneOffset } from '../../src/features/document/rendering/document-scene.ts'
import { documentLayoutShapes } from '../../src/features/document/layout/document-shape-layout.ts'
import { DOCUMENT_SHAPE_UI_COMMANDS } from '../../src/api/document-shape-editors.ts'
import DocumentWorkbench from '../../src/components/DocumentWorkbench.vue'

// Deferred fixture: public Workbench presentation props, real Facade, Canvas,
// permissions and per-document history. It uses the existing Workbench server.
const initial = createBlankDocument()
initial.id = 'page-presentation-document'; initial.name = 'Page presentation'
initial.page = { width: 520, height: 640, marginTop: 40, marginBottom: 40, marginLeft: 40, marginRight: 40 }
initial.blocks = [0, 1, 2].flatMap(index => [
  ...(index ? [{ id: `presentation-break-${index}`, type: 'pageBreak', runs: [], metadata: {} }] : []),
  { ...createParagraph(`Heading ${index + 1}`), id: `presentation-heading-${index}`, type: 'heading', level: 1 },
  { ...createParagraph(`Page ${index + 1} public words`), id: `presentation-body-${index}` },
])
initial.metadata = { ...initial.metadata, documentFlavor: new URLSearchParams(location.search).get('flavor') === 'modern' ? 2 : 1, documentZoomRatio: 1 }
const studio = new OfficeStudio({ document: initial, currentUserId: 'editor' })
studio.activateDocument(initial.id)
const office = FOffice.newAPI(studio), api = new FDocument(studio, initial.id)
const model = shallowRef(api.getModel()), workbench = ref(), presentation = ref({}), variant = ref('classic'), dark = ref(false)
const notices = [], owners = new WeakMap()
let ownerSequence = 0, retired
const json = value => value === undefined ? undefined : JSON.parse(JSON.stringify(value))
async function settled() {
  await nextTick(); await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))); await nextTick()
}
function live() {
  const component = workbench.value?.$, state = component?.setupState, canvas = state?.canvasRef
  return { component, state, canvas, publication: state?.footerLayoutPublication, root: canvas?.$?.setupState.scrollRef }
}
function ownerId(owner) {
  if (!owner) return undefined
  if (!owners.has(owner)) owners.set(owner, ++ownerSequence)
  return owners.get(owner)
}
function content() {
  const value = json(api.getModel()), unit = studio.editor.history.units[api.id]
  // This one setting is a view preference, not author content or history.
  if (value.metadata) delete value.metadata.documentZoomRatio
  delete value.modified; delete value.wordCount
  return { model: value, revision: api.getModelRevision(), selection: json(api.getInputState()?.location),
    undo: unit?.undo.length ?? 0, redo: unit?.redo.length ?? 0, dirty: studio.editor.history.isDirty(api.id) }
}
function state() {
  const { state, canvas, publication, root } = live(), layout = canvas?.getLayout(), view = canvas?.$?.setupState.viewport,
    bars = canvas?.$?.setupState.documentScrollbars?.geometry()
  if (!state?.canViewDocument) return { ready: false }
  return { ready: !!state && publication?.complete === true && publication.source === state.model && state.layoutSource === state.model,
    owner: ownerId(canvas?.getLayoutOwner()), generation: publication?.layoutGeneration, fontVersion: publication?.fontVersion,
    layoutType: layout?.pageLayoutType, pages: layout?.pages.map(({ index, x, y, width, height }) => ({ index, x, y, width, height })) ?? [],
    zoom: api.getZoomRatio() * 100, scrollLeft: root?.scrollLeft ?? 0, scrollTop: root?.scrollTop ?? 0,
    viewZoom: view?.zoom, pageAlign: view?.pageAlign, pagePaddingX: view?.pagePaddingX,
    horizontalScrollbar: !!bars?.horizontal, verticalScrollbar: !!bars?.vertical,
    width: root?.clientWidth ?? 0, height: root?.clientHeight ?? 0, scrollWidth: root?.scrollWidth ?? 0, scrollHeight: root?.scrollHeight ?? 0,
    activeOutlineId: state?.activeOutlineId, backend: canvas?.backend,
    content: content(), notices: [...notices] }
}
const app = createApp({ render: () => h(ConfigProvider, { theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm } }, {
  default: () => h(DocumentWorkbench, { ref: workbench, modelValue: model.value, documentApi: api, studio,
    showHeader: true, showOutline: true, ribbonVariant: variant.value, ...presentation.value,
    'onUpdate:modelValue': value => { model.value = value }, onUndo: () => api.undo(), onRedo: () => api.redo(), onNotify: value => notices.push(value),
  }),
}) }).use(studio.pinia).use(createOfficeI18n())
app.mount('#app')
window.documentPagePresentationFixture = {
  state,
  async configure(options = {}, nextVariant) {
    presentation.value = { ...options }; if (nextVariant) variant.value = nextVariant
    await settled(); return state()
  },
  async configureFit(options, width = 420, kind = 'selector') {
    let target = document.getElementById('presentation-fit-container')
    if (!target) {
      target = document.createElement('div'); target.id = 'presentation-fit-container'
      target.style.cssText = 'position:absolute;left:-10000px;top:0;height:1px;pointer-events:none'
      document.body.append(target)
    }
    target.style.width = `${width}px`
    presentation.value = { ...presentation.value, fitToWidth: options,
      container: kind === 'element' ? target : kind === 'id' ? target.id : '#presentation-fit-container' }
    await settled(); return state()
  },
  async setContainerWidth(width) {
    const target = document.getElementById('presentation-fit-container')
    if (!target) throw new Error('Expected an existing fit container')
    target.style.width = `${width}px`; await settled(); return state()
  },
  async appearance(locale = 'zh-CN', direction, isDark = false, region = locale) {
    office.setLocale(locale); office.setRegion(region)
    studio.regionalSettings.setDirection(direction)
    dark.value = isDark; studio.toggleDarkMode(isDark); await settled(); return state()
  },
  async select(index = 0, offset = 0) {
    const point = { blockId: `presentation-body-${index}`, offset }
    api.setInputSelection({ anchor: point, focus: point }); await settled(); return state()
  },
  async insertFitDrawing() {
    const shape = api.insertShape({ id: 'presentation-fit-shape', shapeType: 'rect', transform: { width: 360, height: 320 },
      placement: { wrappingStyle: 'inFrontOfText', anchor: { paragraphId: 'presentation-body-0', position: 'offset', offset: 0 },
        position: { horizontalOffset: 80, verticalOffset: 150, verticalRelativeFrom: 0 } } })
    if (!shape) throw new Error('Expected the public shape insertion to succeed')
    api.setZoomRatio(.1); model.value = api.getModel(); await settled(); return state()
  },
  drawingState() {
    const { canvas } = live(), core = canvas?.$?.setupState
    return { selected: core?.canvasShape?.shape.id === 'presentation-fit-shape',
      geometry: json(api.getModel().shapes?.find(shape => shape.id === 'presentation-fit-shape')?.geometry) }
  },
  drawingPoint(kind = 'center') {
    const { canvas, root } = live(), core = canvas?.$?.setupState, layout = canvas?.getLayout(), view = core?.viewport,
      shape = layout && documentLayoutShapes(layout).find(shape => shape.shape.id === 'presentation-fit-shape'),
      control = core?.drawingControls?.get('shape:presentation-fit-shape')?.controls.find(control => control.kind === kind)
    if (!shape || !root || !view || kind !== 'center' && !control) throw new Error('Expected a current Canvas drawing and prepared control')
    const point = control ?? { x: shape.x + shape.width / 2, y: shape.y + shape.height / 2 }, ratio = view.zoom / 100,
      bounds = root.getBoundingClientRect(), offset = sceneOffset(layout, { ...view, scrollLeft: root.scrollLeft, scrollTop: root.scrollTop })
    return { x: bounds.left + offset.x + point.x * ratio, y: bounds.top + offset.y + point.y * ratio,
      width: control ? control.width * ratio : undefined, height: control ? control.height * ratio : undefined,
      gapX: control && (control.x - shape.x - shape.width) * ratio }
  },
  async toggleDrawingToolbar() {
    if (!studio.executeCommandSync(DOCUMENT_SHAPE_UI_COMMANDS.floating, { unitId: api.id, shapeId: 'presentation-fit-shape' })) {
      throw new Error('Expected the public floating-toolbar operation to succeed')
    }
    await settled(); return state()
  },
  trace(clientX, clientY) {
    const { canvas, root, state } = live(), core = canvas.$.setupState, evt = { clientX, clientY }
    return { target: document.elementFromPoint(clientX,clientY)?.outerHTML.slice(0,130), view: core.viewport, scrollLeft: root.scrollLeft,
      xy: core.coordinatesFromEvent(evt), point: core.pointFromEvent(evt), selected: state.selection, api: content().selection,
      active: document.activeElement?.outerHTML.slice(0,80), pages: core.editingLayout.pageContent.map(p => p.lines.map(l=>l.target.blockId)) }
  },
  point(index = 0, offset = 1) {
    const { canvas, root } = live(), layout = canvas?.getLayout(), view = canvas?.$?.setupState.viewport,
      line = layout?.lines.find(line => line.target.blockId === `presentation-body-${index}`),
      glyph = line?.glyphs.find(glyph => glyph.offset <= offset && glyph.end > offset), ratio = (view?.zoom ?? api.getZoomRatio() * 100) / 100
    if (!root || !layout || !line || !glyph) throw new Error('Expected a current physical page and text glyph')
    const bounds = root.getBoundingClientRect(), shift = sceneOffset(layout, { ...view, width: root.clientWidth, height: root.clientHeight,
      scrollLeft: root.scrollLeft, scrollTop: root.scrollTop, zoom: ratio * 100 })
    return { x: bounds.left + shift.x + (glyph.x + glyph.width / 4) * ratio, y: bounds.top + shift.y + (line.y + line.height / 2) * ratio }
  },
  async setViewAllowed(allowed, options) {
    if (options) presentation.value = { ...options }
    api.setPermissionRules(allowed ? [] : [{ id: 'presentation-view-denied', scope: 'document', action: 'view', effect: 'deny', userIds: ['editor'] }])
    model.value = api.getModel(); await settled(); return state()
  },
  async refreshLayout() {
    live().canvas?.$?.setupState.relayout(); await settled(); return state()
  },
  async remountCanvas() {
    const { component, state: current, canvas, publication } = live()
    if (!component || !canvas || !publication) throw new Error('Expected a live Workbench Canvas')
    retired = { source: current.model, layout: canvas.getLayout(), owner: canvas.getLayoutOwner(), emit: canvas.$.emit,
      generation: publication.layoutGeneration, fontVersion: publication.fontVersion }
    // Retire only the child vnode in this dev fixture. The Workbench, its model
    // and Facade stay alive; the next actual render mounts a fresh Canvas.
    canvas.$.vnode.key = Symbol('retired-document-canvas')
    canvas.$.parent.proxy.$forceUpdate(); await settled(); return state()
  },
  publishRetired() {
    if (!retired) throw new Error('Expected a truly unmounted Canvas')
    retired.emit('layout', retired.layout, retired.source, retired.owner)
    retired.emit('layout-state', { source: retired.source, layout: retired.layout, complete: true,
      layoutGeneration: retired.generation + 1000, fontVersion: retired.fontVersion + 1000, engine: 'main-thread' }, retired.owner)
    retired.emit('viewport-change', { top: 0, bottom: 640, left: 0, right: 520, pageIndex: 2, reason: 'scroll' }, retired.source, retired.owner)
    return state()
  },
  async undo() { api.undo(); model.value = api.getModel(); await settled(); return state() },
  async redo() { api.redo(); model.value = api.getModel(); await settled(); return state() },
  async dispose() { app.unmount(); studio.dispose(); await nextTick() },
}
window.addEventListener('pagehide', () => { app.unmount(); studio.dispose() }, { once: true })
