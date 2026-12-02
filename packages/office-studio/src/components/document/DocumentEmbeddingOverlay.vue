<script setup lang="ts">
import { Button, Space, Tooltip, theme } from 'antdv-next'
import { computed, defineAsyncComponent, onActivated, onDeactivated, provide, ref, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio'
import type { DocumentModel } from '../../domain/model'
import type { DocumentPermissionContext } from '../../features/document/permissions/document-permissions'
import type { DocumentLayout } from '../../features/document/layout/document-layout-types'
import { documentEmbeddedLayoutFrames, documentEmbeddedViewportFrames, type DocumentEmbeddedLayoutFrame,
  type DocumentEmbeddedViewportFrame } from '../../features/document/layout/document-embedded-layout'
import { sceneOffset, type DocumentViewport } from '../../features/document/rendering/document-scene'
import { WorkbenchDisplayKey, type WorkbenchDisplay } from '../../platform/workbench-display'

const OfficeEmbeddedSheetTab = defineAsyncComponent(() => import('../../features/collaboration/views/OfficeEmbeddedSheetTab.vue'))
const props = defineProps<{ studio: OfficeStudio; model: DocumentModel; layout: DocumentLayout; viewport: DocumentViewport;
  permission?: DocumentPermissionContext; active: boolean; disabled?: boolean }>()
const emit = defineEmits<{ enter: [frame: DocumentEmbeddedLayoutFrame]; open: [frame: DocumentEmbeddedLayoutFrame];
  'return-focus': [] }>()
// Parent display zoom is already represented by the embedding frame. Each
// child workbench keeps its own chrome and editor zoom within that frame.
provide(WorkbenchDisplayKey, ref<WorkbenchDisplay>({ chrome: 'full', zoom: 100 }))
const { token } = theme.useToken()
const mountedActive = ref(true), focusedKey = ref<string>()
const enabled = computed(() => mountedActive.value && props.active)
const frames = computed(() => enabled.value
  ? documentEmbeddedLayoutFrames(props.model, props.layout, props.permission) : [])
const entries = computed(() => documentEmbeddedViewportFrames(frames.value, props.viewport, sceneOffset(props.layout, props.viewport)))
const overlayStyle = computed(() => ({ '--embedded-background': token.value.colorBgContainer,
  '--embedded-border': token.value.colorBorder, '--embedded-text': token.value.colorText,
  '--embedded-focus': token.value.colorPrimary }))
function clipStyle(entry: DocumentEmbeddedViewportFrame) {
  return { left: `${entry.clip.x}px`, top: `${entry.clip.y}px`, width: `${entry.clip.width}px`, height: `${entry.clip.height}px` }
}
function childStyle(entry: DocumentEmbeddedViewportFrame) {
  return { left: `${entry.content.x}px`, top: `${entry.content.y}px`, width: `${entry.content.width}px`,
    height: `${entry.content.height}px`, transform: `scale(${entry.scale})` }
}
function enter(event: Event, entry: DocumentEmbeddedViewportFrame) {
  if (!enabled.value || props.disabled || !entries.value.some(current => current.frame.key === entry.frame.key)) {
    event.preventDefault(); event.stopPropagation(); return
  }
  if (focusedKey.value === entry.frame.key) return
  focusedKey.value = entry.frame.key
  emit('enter', entry.frame)
}
function leave(event: FocusEvent, key: string) {
  if (event.currentTarget instanceof HTMLElement && event.relatedTarget instanceof Node
    && event.currentTarget.contains(event.relatedTarget)) return
  if (focusedKey.value === key) focusedKey.value = undefined
}
function expand(frame: DocumentEmbeddedLayoutFrame) {
  if (enabled.value && !props.disabled && entries.value.some(entry => entry.frame.key === frame.key)) emit('open', frame)
}
watch(entries, current => { if (focusedKey.value && !current.some(entry => entry.frame.key === focusedKey.value)) focusedKey.value = undefined })
onActivated(() => { mountedActive.value = true })
onDeactivated(() => { mountedActive.value = false; focusedKey.value = undefined })
</script>

<template>
  <div class="document-embedding-overlay" :style="overlayStyle">
    <section v-for="entry in entries" :key="entry.frame.key" class="document-embedding-clip" :style="clipStyle(entry)"
      data-office-embedding-boundary
      :data-document-embedding="entry.frame.hostAnchorId ?? entry.frame.blockId" :data-document-embedding-host="entry.frame.host?.kind ?? 'body'"
      :aria-disabled="disabled" aria-label="正文嵌入文档" @pointerdown.capture="enter($event, entry)" @focusin="enter($event, entry)"
      @focusout="leave($event, entry.frame.key)" @pointerdown.stop @pointermove.stop @pointerup.stop @pointercancel.stop
      @click.stop @dblclick.stop @keydown.stop @keyup.stop @copy.stop @cut.stop @paste.stop @contextmenu.stop>
      <Tooltip v-if="entry.frame.inline" title="打开原生嵌入的 Office 子文档">
        <Button class="document-embedding-inline-open" size="small" :disabled="disabled"
          @click="expand(entry.frame)">打开编辑</Button>
      </Tooltip>
      <div v-else class="document-embedding-child" :style="childStyle(entry)" :inert="disabled">
        <Space class="document-embedding-toolbar" size="small">
          <span>{{ entry.frame.anchor.source && entry.frame.anchor.interaction === 'interactive' ? '嵌入文档' : entry.frame.anchor.snapshot ? '嵌入快照' : '嵌入文档' }}</span>
          <Tooltip title="在更大工作区中打开"><Button size="small" type="text" :disabled="disabled"
            aria-label="放大嵌入文档" @click="expand(entry.frame)">放大编辑</Button></Tooltip>
          <Button size="small" type="text" :disabled="disabled" @click="emit('return-focus')">返回文档</Button>
        </Space>
        <OfficeEmbeddedSheetTab :studio="studio" :unit-id="model.id!" :tab="entry.frame.anchor" :active="enabled"
          class="document-embedding-workbench" />
      </div>
    </section>
  </div>
</template>

<style scoped>
.document-embedding-overlay { position: absolute; inset: 0; z-index: 3; pointer-events: none; }
.document-embedding-clip { position: absolute; overflow: hidden; pointer-events: auto; }
.document-embedding-inline-open { position: absolute; inset-inline-end: 4px; bottom: 4px; }
.document-embedding-child { position: absolute; display: flex; flex-direction: column; min-width: 0; min-height: 0;
  transform-origin: top left; background: var(--embedded-background); color: var(--embedded-text); }
.document-embedding-child:focus-within { outline: 1px solid var(--embedded-focus); outline-offset: -1px; }
.document-embedding-toolbar { flex: none; height: 32px; padding-inline: 8px; border-bottom: 1px solid var(--embedded-border); }
.document-embedding-workbench { display: flex; flex: 1; min-height: 0; min-width: 0; }
</style>
