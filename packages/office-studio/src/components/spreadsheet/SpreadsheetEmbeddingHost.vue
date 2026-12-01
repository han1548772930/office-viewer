<script setup lang="ts">
import { Alert, Button, Drawer, Space, Tooltip, theme } from 'antdv-next'
import { computed, defineAsyncComponent, nextTick, onBeforeUnmount, onMounted, provide, ref, shallowRef, watch,
  type ComponentPublicInstance } from 'vue'
import type { OfficeStudio } from '../../api/office-studio'
import { drawingAffinePoint, multiplyDrawingAffine } from '../../domain/drawing-affine'
import { officeEmbedCanvasLocalFrame } from '../../features/embedding/office-embed-client-point'
import { sheetEmbeddingLivePane, sheetEmbeddingToolbarPane, type SheetEmbeddingLayout, type SheetEmbeddingPaneLayout,
  type SheetEmbeddingToolbarPane } from '../../features/sheet-workbench/sheet-embedding-layout'
import { historyDefaultWorksheetId } from '../../features/history/office-history-access'
import type { OfficeHistoryLocation } from '../../features/history/office-history-diff'
import type { OfficeEmbeddedView } from '../../features/collaboration/office-server-plugin'
import { WorkbenchDisplayKey, type WorkbenchDisplay } from '../../platform/workbench-display'
import { equivalentModelData } from '../../platform/commands/model-equivalence'
import { loadSheetEmbeddingPreview, sheetEmbeddingModelReadable, sheetEmbeddingPreviewModel, sheetEmbeddingViewModel,
  sheetEmbeddingWorksheetContentHeight, type SheetEmbeddingPreview } from '../../features/sheet-workbench/sheet-embedding-preview'

const OfficeEmbeddedSheetTab = defineAsyncComponent(() => import('../../features/collaboration/views/OfficeEmbeddedSheetTab.vue'))
const OfficeHistoryCanvas = defineAsyncComponent(() => import('../../features/history/views/OfficeHistoryCanvas.vue'))
const props = defineProps<{ studio: OfficeStudio; unitId: string; layout: SheetEmbeddingLayout; active: boolean; disabled?: boolean; expanded?: boolean; selected?: boolean }>()
const emit = defineEmits<{ enter: [shapeId: string]; expand: [shapeId: string]; collapse: []; 'return-focus': [];
  'host-wheel': [value: { deltaX: number; deltaY: number; deltaMode: number }]; 'host-pointer': [event: PointerEvent];
  'content-height': [shapeId: string, height: number | undefined] }>()
const { token } = theme.useToken()
// Host zoom projects the frame once. A child keeps its own editor zoom/chrome.
provide(WorkbenchDisplayKey, ref<WorkbenchDisplay>({ chrome: 'full', zoom: 100 }))
const frameElement = ref<HTMLElement | null>(null), drawerTarget = ref<HTMLElement | null>(null), preferredPaneKey = ref<string>()
const childTab = ref<{ view?: OfficeEmbeddedView; loading: boolean; error: string; retry(): Promise<void> }>(), entered = ref(false), editing = ref(false)
const view = computed(() => childTab.value?.view)
const runtimeMounted = computed(() => props.layout.policy.runtimeMountMode === 'always' || entered.value || !!props.expanded)
const runtimeStage = computed(() => props.expanded || editing.value && props.selected ? 'stage2' : props.selected ? 'stage1' : 'inactive')
const preview = shallowRef<SheetEmbeddingPreview>(), previewLoading = ref(false), previewError = ref('')
const sourceGeneration = ref(0)
const previewModel = computed(() => {
  void sourceGeneration.value
  const model = sheetEmbeddingViewModel(view.value) ?? sheetEmbeddingPreviewModel(preview.value)
  return model && sheetEmbeddingModelReadable(model, props.layout.anchor, props.studio.currentUserId) ? model : undefined
})
const previewLocation = computed<OfficeHistoryLocation | undefined>(() => {
  const model = previewModel.value
  if (model?.kind !== 'workbook') return
  const sheetId = historyDefaultWorksheetId(model, props.studio.currentUserId, props.layout.anchor.displayTarget?.subUnitId)
  return sheetId ? { kind: 'sheet', sheetId, label: model.sheets.find(sheet => sheet.id === sheetId)!.name } : undefined
})
const previewRevision = computed(() => {
  void sourceGeneration.value
  return view.value?.mode === 'snapshot' ? view.value.revision : preview.value?.revision
  ?? (previewModel.value?.kind === 'workbook' ? (view.value?.mode === 'reference' ? view.value.studio : preview.value?.studio)?.getWorkbookRevision(previewModel.value.id!)
    : (view.value?.mode === 'reference' ? view.value.studio : preview.value?.studio)?.getDocumentRevision(previewModel.value?.id ?? '')) ?? 0
})
const passiveError = computed(() => previewError.value || (runtimeMounted.value ? childTab.value?.error
  : preview.value && !preview.value.active.value ? '嵌入关系或查看权限已失效。' : '') || '')
const passiveLoading = computed(() => previewLoading.value || runtimeMounted.value && !view.value && !passiveError.value)
const livePane = computed(() => sheetEmbeddingLivePane(props.layout.panes, preferredPaneKey.value))
const passivePanes = computed(() => props.layout.panes.filter(pane => props.expanded || pane.key !== livePane.value?.key))
// Mirrors copy only canvases. The toolbar therefore leaves the clipped live frame
// for its own chrome layer; the frame keeps an equal band so child layout is stable.
const toolbarPane = computed(() => props.expanded ? undefined : sheetEmbeddingToolbarPane(props.layout.panes, livePane.value?.key))
const toolbarTarget = ref<HTMLElement | null>(null)
const toolbarDetached = computed(() => !!toolbarPane.value && !!toolbarTarget.value)
const blocked = computed(() => props.disabled || !props.layout.selectable)
const mirrorError = ref('')
const mirrorCanvases = new Map<string, HTMLCanvasElement>()
const mirrorStats = { copies: 0, sourcePixelBytes: 0, backingBytes: 0, paints: 0 }
defineExpose({ mirrorStats, view, runtimeMounted, runtimeStage })
let pendingFrame = 0, disposed = false, observer: MutationObserver | undefined, resizeObserver: ResizeObserver | undefined
let previewRequest: AbortController | undefined, heightModel: unknown, worksheetHeight = 0
// DocumentCanvasViewport shows emptyLayout()'s default-page placeholder until the
// model layout is prepared, and dispatches office-canvas-rendered only after it
// paints that prepared layout. Only such viewports report Docs content height.
let paintedDocumentViewports = new WeakSet<Element>()
const hostStyle = computed(() => ({ zIndex: props.layout.order + 1, '--sheet-embed-background': token.value.colorBgContainer,
  '--sheet-embed-border': token.value.colorBorder, '--sheet-embed-text': token.value.colorText,
  '--sheet-embed-focus': token.value.colorPrimary }))

function clipStyle(pane: Pick<SheetEmbeddingPaneLayout, 'clip'>) {
  return { left: `${pane.clip.x}px`, top: `${pane.clip.y}px`, width: `${pane.clip.width}px`, height: `${pane.clip.height}px` }
}
function toolbarStyle(pane: SheetEmbeddingToolbarPane) {
  const { a, b, c, d, e, f } = pane.frame.matrix
  return { width: `${pane.frame.width}px`, transform: `matrix(${a}, ${b}, ${c}, ${d}, ${e - pane.clip.x}, ${f - pane.clip.y})` }
}
function frameStyle(pane: SheetEmbeddingPaneLayout) {
  if (props.expanded) return { width: '100%', height: '100%', transform: 'none' }
  const { a, b, c, d, e, f } = pane.frame.matrix
  return { width: `${pane.frame.width}px`, height: `${pane.frame.height}px`,
    transform: `matrix(${a}, ${b}, ${c}, ${d}, ${e - pane.clip.x}, ${f - pane.clip.y})` }
}
function passiveClipStyle(pane: SheetEmbeddingPaneLayout) {
  const points = [[0, 0], [pane.frame.width, 0], [pane.frame.width, pane.frame.height], [0, pane.frame.height]]
    .map(([x, y]) => drawingAffinePoint(pane.frame.matrix, x!, y!))
  return { ...clipStyle(pane), clipPath: `polygon(${points.map(point => `${point.x - pane.clip.x}px ${point.y - pane.clip.y}px`).join(', ')})` }
}
function releaseCanvas(canvas: HTMLCanvasElement) { canvas.width = canvas.height = 1 }
function setMirror(key: string, value: Element | ComponentPublicInstance | null): void {
  const previous = mirrorCanvases.get(key)
  if (previous && previous !== value) releaseCanvas(previous)
  if (value instanceof HTMLCanvasElement) mirrorCanvases.set(key, value)
  else mirrorCanvases.delete(key)
  scheduleMirrors()
}
function scheduleMirrors(): void {
  if (!disposed && props.active && !pendingFrame) pendingFrame = requestAnimationFrame(paintMirrors)
}
function paintMirrors(): void {
  pendingFrame = 0
  if (disposed || !props.active || !frameElement.value) return
  measureContentHeight()
  const ratio = frameElement.value.ownerDocument.defaultView?.devicePixelRatio || 1
  const pixels = passivePanes.value.reduce((total, pane) => total + Math.ceil(pane.clip.width * ratio) * Math.ceil(pane.clip.height * ratio), 0)
  // Only pane-sized buffers are retained. A 100,000px author frame never
  // allocates a mirror of its full bounds.
  if (pixels * 4 > 64 * 1024 * 1024) {
    for (const canvas of mirrorCanvases.values()) releaseCanvas(canvas)
    mirrorStats.backingBytes = 0
    mirrorError.value = '嵌入预览超过当前画布内存预算。'
    return
  }
  try {
    const sources = [...frameElement.value.querySelectorAll('canvas')].filter(canvas => canvas.width > 0 && canvas.height > 0 && canvas.getClientRects().length)
      .map(canvas => ({ canvas, local: officeEmbedCanvasLocalFrame(canvas, frameElement.value!) }))
      .filter(source => source.local.width > 0 && source.local.height > 0)
    let backingBytes = 0
    for (const pane of passivePanes.value) {
      const canvas = mirrorCanvases.get(pane.key)
      if (!canvas) continue
      const width = Math.max(1, Math.ceil(pane.clip.width * ratio)), height = Math.max(1, Math.ceil(pane.clip.height * ratio))
      if (canvas.width !== width) canvas.width = width
      if (canvas.height !== height) canvas.height = height
      backingBytes += width * height * 4
      const context = canvas.getContext('2d')
      if (!context) throw new Error('无法创建嵌入预览画布。')
      context.setTransform(1, 0, 0, 1, 0, 0)
      context.clearRect(0, 0, width, height)
      const author = pane.frame.matrix
      context.setTransform(ratio * author.a, ratio * author.b, ratio * author.c, ratio * author.d,
        ratio * (author.e - pane.clip.x), ratio * (author.f - pane.clip.y))
      context.fillStyle = token.value.colorBgContainer; context.fillRect(0, 0, pane.frame.width, pane.frame.height)
      const previewScale = props.expanded ? { a: pane.frame.width / Math.max(1, frameElement.value.clientWidth), b: 0,
        c: 0, d: pane.frame.height / Math.max(1, frameElement.value.clientHeight), e: 0, f: 0 }
        : { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }
      for (const source of sources) {
        const matrix = multiplyDrawingAffine(pane.frame.matrix, multiplyDrawingAffine(previewScale, source.local.matrix))
        context.setTransform(ratio * matrix.a, ratio * matrix.b, ratio * matrix.c, ratio * matrix.d,
          ratio * (matrix.e - pane.clip.x), ratio * (matrix.f - pane.clip.y))
        context.drawImage(source.canvas, 0, 0, source.local.width, source.local.height)
        mirrorStats.copies++; mirrorStats.sourcePixelBytes += source.canvas.width * source.canvas.height * 4
      }
    }
    mirrorStats.backingBytes = backingBytes; mirrorStats.paints++
    mirrorError.value = ''
  } catch (reason) { mirrorError.value = reason instanceof Error ? reason.message : '嵌入预览绘制失败。' }
}
function childPainted(event: Event): void {
  if (!(event.target instanceof Node) || !frameElement.value?.contains(event.target)) return
  if (event.target instanceof Element && event.target.classList.contains('document-canvas-viewport')) paintedDocumentViewports.add(event.target)
  // Snapshot during the actual render notification. GPU canvas presentation
  // may recycle its contents before a later animation-frame callback.
  if (pendingFrame) cancelAnimationFrame(pendingFrame)
  paintMirrors()
}
function enter(event: Event): void {
  if (!props.active || blocked.value) { event.preventDefault(); event.stopPropagation(); return }
  emit('enter', props.layout.shapeId)
}
function activate(): void {
  if (!props.active || blocked.value) return
  entered.value = true; editing.value = true; emit('enter', props.layout.shapeId)
  void nextTick(focusChild)
}
function focusChild(): void {
  const input = frameElement.value?.querySelector('.sheet-embedding-runtime .document-input-bridge, .sheet-embedding-runtime [role="grid"][tabindex], .sheet-embedding-runtime [role="document"][tabindex]')
  if (input instanceof HTMLElement) input.focus({ preventScroll: true })
}
function selectPreview(event: PointerEvent): void {
  enter(event)
  if (props.active && !blocked.value && event.button === 0) emit('host-pointer', event)
}
function moveHost(event: PointerEvent): void {
  if (event.button !== 0 || !props.active || blocked.value || !props.layout.policy.allowTransform) return
  editing.value = false; emit('enter', props.layout.shapeId); emit('host-pointer', event)
}
function returnHost(): void { editing.value = false; emit('return-focus') }
function activatePane(event: Event, pane: SheetEmbeddingPaneLayout): void {
  enter(event)
  if (!props.active || blocked.value) return
  preferredPaneKey.value = pane.key
  activate()
}
function hostWheel(event: WheelEvent): void {
  const source = props.layout.anchor.sourceMeta
  const deltaX = source?.horizontalWheelMode === 'host' ? event.deltaX : 0
  const deltaY = source?.verticalWheelMode === 'host' ? event.deltaY : 0
  if (!deltaX && !deltaY) return
  event.preventDefault(); event.stopPropagation()
  if (props.active) emit('host-wheel', { deltaX, deltaY, deltaMode: event.deltaMode })
}
function expand(): void { if (props.active && !blocked.value) { entered.value = true; editing.value = true; emit('expand', props.layout.shapeId) } }
function releasePreview(): void { previewRequest?.abort(); previewRequest = undefined; preview.value?.dispose(); preview.value = undefined }
async function openPreview(): Promise<void> {
  releasePreview(); previewError.value = ''; previewLoading.value = false
  if (!props.active || runtimeMounted.value) return
  const request = new AbortController(); previewRequest = request; previewLoading.value = true
  try {
    const result = await loadSheetEmbeddingPreview(props.studio, props.unitId, props.layout.anchor, request.signal)
    if (previewRequest !== request || request.signal.aborted) { result.dispose(); return }
    preview.value = result
  } catch (reason) { if (previewRequest === request && !request.signal.aborted) previewError.value = reason instanceof Error ? reason.message : '嵌入预览打开失败。' }
  finally { if (previewRequest === request) previewLoading.value = false }
}
async function retryPreview(): Promise<void> {
  if (runtimeMounted.value) await childTab.value?.retry()
  else await openPreview()
}
function measureContentHeight(): void {
  if (props.layout.policy.resizeBehavior !== 'height-auto' || props.expanded || !frameElement.value || !previewModel.value) return
  const root = frameElement.value, model = previewModel.value
  const content = root.querySelector(runtimeStage.value === 'stage2' ? '.sheet-embedding-runtime' : '.sheet-embedding-preview')
  if (!(content instanceof HTMLElement)) return
  const viewport = content.querySelector(model.kind === 'document' ? '.document-canvas-viewport' : '[role="grid"][aria-label="工作表画布"]')
  if (!(viewport instanceof HTMLElement) || viewport.clientHeight <= 0) return
  let height = 0
  if (model.kind === 'document') {
    if (!paintedDocumentViewports.has(viewport)) return
    const spacer = viewport.querySelector('.document-scroll-spacer')
    if (spacer instanceof HTMLElement) height = Number.parseFloat(spacer.style.height)
  } else {
    if (heightModel !== model) { heightModel = model; worksheetHeight = sheetEmbeddingWorksheetContentHeight(model, previewLocation.value?.kind === 'sheet' ? previewLocation.value.sheetId : model.activeSheetId) }
    height = worksheetHeight
  }
  if (Number.isFinite(height) && height > 0) emit('content-height', props.layout.shapeId, root.clientHeight - viewport.clientHeight + height)
}
watch(() => props.studio, (studio, _previous, onCleanup) => {
  const sourceId = () => props.layout.anchor.snapshot ? undefined : view.value?.embedding.childId ?? preview.value?.unitId
  const changed = studio.events.addEvent('ContentChanged', event => {
    if (event.unitId === sourceId()) { sourceGeneration.value++; scheduleMirrors() }
  })
  const permission = studio.events.addEvent('ContentReadPermissionChanged', event => {
    if (event.unitId === sourceId()) { sourceGeneration.value++; scheduleMirrors() }
  })
  const removed = (id: string) => {
    if (id !== sourceId()) return
    releasePreview(); sourceGeneration.value++; previewError.value = '嵌入来源已关闭。'
  }
  const workbook = studio.events.addEvent('WorkbookDisposed', event => removed(event.workbookId))
  const document = studio.events.addEvent('DocDisposed', event => removed(event.unitId))
  onCleanup(() => { changed.dispose(); permission.dispose(); workbook.dispose(); document.dispose() })
}, { immediate: true })
watch([() => props.studio, () => props.unitId, () => props.layout.anchor, () => props.active, () => props.studio.currentUserId, runtimeMounted], () => { void openPreview() }, { immediate: true })
watch(() => props.selected, selected => { if (!selected && !props.expanded) editing.value = false })
watch(() => previewModel.value?.kind === 'document' ? previewModel.value.id : undefined, () => { paintedDocumentViewports = new WeakSet() })
watch(() => props.layout.anchor, (anchor, previous) => {
  // OfficeEmbeddedSheetTab keeps the same live child for these fields, so the
  // edit stage stays too; only a different locator/snapshot leaves stage 2.
  if (!previous || !equivalentModelData(previous, anchor, ['displayTarget', 'interaction', 'sourceMeta'])) { entered.value = false; editing.value = false }
  heightModel = undefined; emit('content-height', props.layout.shapeId, undefined)
})
watch(() => props.expanded, expanded => { void nextTick(() => { if (expanded) focusChild(); scheduleMirrors() }) })
watch([() => props.layout.panes, () => props.layout.worldFrame, () => props.active, runtimeStage, previewModel, previewRevision, () => token.value], scheduleMirrors, { flush: 'post' })
onMounted(() => {
  if (!frameElement.value) return
  observer = new MutationObserver(scheduleMirrors)
  observer.observe(frameElement.value, { childList: true, subtree: true, attributes: true, attributeFilter: ['width', 'height', 'style', 'class'] })
  resizeObserver = new ResizeObserver(scheduleMirrors); resizeObserver.observe(frameElement.value)
  scheduleMirrors()
})
onBeforeUnmount(() => {
  disposed = true; cancelAnimationFrame(pendingFrame); pendingFrame = 0
  releasePreview(); emit('content-height', props.layout.shapeId, undefined)
  observer?.disconnect(); resizeObserver?.disconnect()
  for (const canvas of mirrorCanvases.values()) releaseCanvas(canvas)
  mirrorCanvases.clear(); mirrorStats.backingBytes = 0
})
</script>

<template>
  <div class="sheet-embedding-host" :style="hostStyle" :data-sheet-embedding-host="layout.shapeId" :data-embed-runtime-stage="runtimeStage">
    <div v-if="toolbarPane" class="sheet-embedding-clip sheet-embedding-chrome" :style="clipStyle(toolbarPane)" :inert="blocked"
      data-office-embedding-boundary @pointerdown.capture="enter" @focusin="enter"
      @pointerdown.stop @pointermove.stop @pointerup.stop @pointercancel.stop @click.stop @dblclick.stop
      @keydown.stop @keyup.stop @copy.stop @cut.stop @paste.stop @contextmenu.stop @wheel.capture="hostWheel" @wheel.stop>
      <div ref="toolbarTarget" class="sheet-embedding-chrome-frame" :style="toolbarStyle(toolbarPane)" />
    </div>
    <section v-for="pane in passivePanes" :key="pane.key" class="sheet-embedding-clip sheet-embedding-passive"
      :style="passiveClipStyle(pane)" data-office-embedding-boundary :data-sheet-embedding-pane="pane.key" aria-label="嵌入文档预览"
      @pointerdown.stop @pointermove.stop @pointerup.stop @pointercancel.stop @click.stop @dblclick.stop="activatePane($event, pane)"
      @keydown.stop @keyup.stop @copy.stop @cut.stop @paste.stop @contextmenu.stop @wheel.capture="hostWheel" @wheel.stop>
      <canvas :ref="value => setMirror(pane.key, value)" class="sheet-embedding-mirror" aria-hidden="true" />
      <Tooltip title="在当前冻结区域中编辑同一子文档"><Button class="sheet-embedding-activate" size="small" :disabled="blocked"
        aria-label="在此区域编辑嵌入文档" @click="activatePane($event, pane)">在此区域编辑</Button></Tooltip>
    </section>
    <section v-if="livePane" class="sheet-embedding-clip sheet-embedding-live" :style="clipStyle(livePane)"
      data-office-embedding-boundary :data-sheet-embedding-pane="livePane.key" :data-sheet-embedding="layout.shapeId"
      aria-label="工作表内嵌文档" :aria-disabled="blocked" @pointerdown.capture="enter" @focusin="enter"
      @pointerdown.stop @pointermove.stop @pointerup.stop @pointercancel.stop @click.stop @dblclick.stop
      @keydown.stop @keyup.stop @copy.stop @cut.stop @paste.stop @contextmenu.stop @wheel.capture="hostWheel" @wheel.stop>
      <Teleport :to="drawerTarget ?? 'body'" :disabled="!expanded || !drawerTarget">
      <div ref="frameElement" class="sheet-embedding-child" :style="frameStyle(livePane)" :inert="blocked" data-office-embedding-boundary
        @office-canvas-rendered="childPainted" @scroll.capture="scheduleMirrors">
        <div v-if="toolbarDetached" class="sheet-embedding-toolbar-band" aria-hidden="true" />
        <Teleport :to="toolbarTarget ?? 'body'" :disabled="!toolbarDetached">
        <Space class="sheet-embedding-toolbar" size="small">
          <span>{{ layout.anchor.snapshot ? '嵌入快照' : '嵌入文档' }}</span>
          <Tooltip v-if="layout.policy.allowTransform && !expanded" title="拖动宿主对象，内容保持独立"><Button size="small" type="text" :disabled="blocked" aria-label="移动嵌入宿主" @pointerdown="moveHost">移动</Button></Tooltip>
          <Button v-if="runtimeStage !== 'stage2'" size="small" type="text" :disabled="blocked" aria-label="进入嵌入编辑" @click="activate">进入编辑</Button>
          <Button v-else-if="!expanded" size="small" type="text" :disabled="blocked" aria-label="选择嵌入宿主" @click="editing = false">选择对象</Button>
          <Tooltip v-if="!expanded" title="在更大工作区中打开"><Button size="small" type="text" :disabled="blocked" aria-label="放大嵌入文档" @click="expand">放大编辑</Button></Tooltip>
          <Button v-else size="small" type="text" :disabled="blocked" @click="emit('collapse')">返回原位</Button>
          <Button size="small" type="text" :disabled="blocked" @click="returnHost">返回表格</Button>
        </Space>
        </Teleport>
        <OfficeEmbeddedSheetTab v-if="runtimeMounted" v-show="runtimeStage === 'stage2'" ref="childTab" :studio="studio" :unit-id="unitId" :tab="layout.anchor" :active="active"
          class="sheet-embedding-workbench sheet-embedding-runtime" :inert="runtimeStage !== 'stage2'" />
        <section v-if="runtimeStage !== 'stage2'" class="sheet-embedding-preview" data-office-embedding-boundary>
          <OfficeHistoryCanvas v-if="previewModel" class="sheet-embedding-workbench" :model="previewModel" :revision="previewRevision"
            :user-id="studio.currentUserId" :zoom="100" :can-copy="false" :location="previewLocation" inert />
          <Alert v-else-if="passiveError" type="warning" show-icon :message="passiveError"><template #action><Button size="small" @click="retryPreview">重试</Button></template></Alert>
          <Alert v-else-if="passiveLoading" type="info" message="正在读取嵌入内容" />
          <Button v-if="previewModel || passiveLoading || !passiveError" class="sheet-embedding-select-preview" type="text" :disabled="blocked" aria-label="选择嵌入对象"
            @pointerdown="selectPreview" @dblclick="activate" @keydown.enter="activate" @keydown.space.prevent="activate" />
        </section>
        <Alert v-if="mirrorError" class="sheet-embedding-error" type="warning" show-icon :message="mirrorError" />
      </div>
      </Teleport>
    </section>
    <Drawer :open="expanded" :size="1080" title="嵌入文档" :force-render="true" :destroy-on-hidden="false" :auto-focus="false" @close="emit('collapse')">
      <section ref="drawerTarget" class="sheet-embedding-expanded" data-office-embedding-boundary
        @pointerdown.capture="enter" @focusin="enter" @keydown.stop @keyup.stop @copy.stop @cut.stop @paste.stop @contextmenu.stop
        @wheel.capture="hostWheel" @wheel.stop />
    </Drawer>
  </div>
</template>

<style scoped>
.sheet-embedding-host { position: absolute; inset: 0; pointer-events: none; }
.sheet-embedding-clip { position: absolute; overflow: hidden; pointer-events: none; }
.sheet-embedding-child { position: absolute; left: 0; top: 0; display: flex; flex-direction: column; min-width: 0; min-height: 0;
  transform-origin: top left; background: var(--sheet-embed-background); color: var(--sheet-embed-text); pointer-events: auto; touch-action: auto; }
.sheet-embedding-child:focus-within { outline: 1px solid var(--sheet-embed-focus); outline-offset: -1px; }
.sheet-embedding-toolbar { flex: none; height: 32px; padding-inline: 8px; border-bottom: 1px solid var(--sheet-embed-border); }
.sheet-embedding-toolbar-band { flex: none; height: 32px; border-bottom: 1px solid transparent; }
.sheet-embedding-chrome { z-index: 1; }
.sheet-embedding-chrome-frame { position: absolute; left: 0; top: 0; display: flex; flex-direction: column; transform-origin: top left;
  background: var(--sheet-embed-background); color: var(--sheet-embed-text); pointer-events: auto; }
.sheet-embedding-workbench { display: flex; flex: 1; min-height: 0; min-width: 0; }
.sheet-embedding-preview { position: relative; display: flex; flex: 1; min-height: 0; overflow: hidden; }
.sheet-embedding-select-preview { position: absolute; inset: 0; width: 100%; height: 100%; padding: 0; border: 0; border-radius: 0; }
.sheet-embedding-select-preview:hover, .sheet-embedding-select-preview:focus { background: transparent !important; }
.sheet-embedding-expanded { position: relative; height: 100%; min-width: 0; min-height: 0; }
.sheet-embedding-mirror { position: absolute; inset: 0; width: 100%; height: 100%; pointer-events: auto; }
.sheet-embedding-activate { position: absolute; bottom: 4px; right: 4px; max-width: calc(100% - 8px); pointer-events: auto; }
.sheet-embedding-error { position: absolute; left: 4px; right: 4px; bottom: 4px; }
</style>
