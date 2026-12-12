<script setup lang="ts">
import { onBeforeUnmount, onMounted, ref, watch } from 'vue'
import type { RenderRect } from '../../rendering/contracts.ts'
import { Button, Popover, Tooltip } from 'antdv-next'
import { Copy, Link, Pencil, Unlink } from 'lucide-vue-next'
import type { SheetHyperlinkLabels } from '../../i18n/sheets/locales/hyperlink.ts'
import type { SheetHyperlinkAccess, SheetHyperlinkHit } from '../../features/sheet-workbench/sheet-hyperlink.ts'

const props = defineProps<{
  anchor: RenderRect
  labels: SheetHyperlinkLabels
  items: { link: SheetHyperlinkHit; access: SheetHyperlinkAccess }[]
}>()
const popup = ref<{ forceAlign(): void }>()
watch(() => props.anchor, () => popup.value?.forceAlign(), { flush: 'post' })
const emit = defineEmits<{ action: [action: 'open' | 'copy' | 'edit' | 'remove', link: SheetHyperlinkHit]; enter: []; leave: []; dismiss: []; close: [] }>()
const list = ref<HTMLElement>()
const hovering = ref(false)
function onPointerLeave() {
  hovering.value = false
  if (!list.value?.contains(document.activeElement)) emit('leave')
}
function onFocusOut(event: FocusEvent) {
  if (!hovering.value && !(event.relatedTarget instanceof Node && list.value?.contains(event.relatedTarget))) emit('leave')
}
function outside(event: Event) {
  if (!list.value || !event.composedPath().includes(list.value)) emit('close')
}
onMounted(() => {
  document.addEventListener('pointerdown', outside, true)
  document.addEventListener('contextmenu', outside, true)
})
onBeforeUnmount(() => {
  document.removeEventListener('pointerdown', outside, true)
  document.removeEventListener('contextmenu', outside, true)
})
function onKeydown(event: KeyboardEvent) {
  if (event.key === 'Escape' && !event.isComposing && event.keyCode !== 229) {
    event.preventDefault()
    emit('dismiss')
  }
}
</script>

<template>
  <Popover ref="popup" :trigger="[]" :open="true" placement="bottomLeft" :arrow="false" :auto-adjust-overflow="true">
    <span aria-hidden="true" class="canvas-hyperlink-popup-anchor" :style="{ left: `${anchor.x}px`, top: `${anchor.y}px`, width: `${anchor.width}px`, height: `${anchor.height}px` }" />
    <template #content>
      <div ref="list" class="canvas-hyperlink-list" @pointerenter="hovering = true; emit('enter')" @pointerleave="onPointerLeave"
        @focusin="emit('enter')" @focusout="onFocusOut" @pointerdown.stop @keydown.stop="onKeydown">
        <div v-for="{ link, access } in items" :key="`${link.key}:${link.offset}:${link.linkId}`" class="canvas-hyperlink-popup">
        <Button type="link" class="canvas-hyperlink-title" :disabled="!access.open" :title="link.target" @click="emit('action', 'open', link)">
          <Link :size="16" aria-hidden="true" /><span>{{ access.valid ? link.display || link.target : labels.invalid }}</span>
        </Button>
        <div class="canvas-hyperlink-actions">
          <Tooltip :title="labels.copy" placement="bottom">
            <Button size="small" type="text" :aria-label="labels.copy" :disabled="!access.copy || !access.valid" @click="emit('action', 'copy', link)"><Copy :size="16" /></Button>
          </Tooltip>
          <Tooltip v-if="access.insert" :title="labels.edit" placement="bottom">
            <Button size="small" type="text" :aria-label="labels.edit" @click="emit('action', 'edit', link)"><Pencil :size="16" /></Button>
          </Tooltip>
          <Tooltip v-if="access.remove" :title="labels.remove" placement="bottom">
            <Button size="small" type="text" :aria-label="labels.remove" @click="emit('action', 'remove', link)"><Unlink :size="16" /></Button>
          </Tooltip>
        </div>
        <div v-if="link.tooltip" class="canvas-hyperlink-popup-tip">{{ link.tooltip }}</div>
        </div>
      </div>
    </template>
  </Popover>
</template>

<style scoped>
.canvas-hyperlink-popup-anchor { position: absolute; width: 1px; height: 1px; pointer-events: none; }
.canvas-hyperlink-list { max-height: calc(100vh - 32px); overflow: auto; }
.canvas-hyperlink-popup + .canvas-hyperlink-popup { margin-top: 8px; }
.canvas-hyperlink-popup { max-width: min(320px, 80vw); display: grid; grid-template-columns: minmax(0, 1fr) auto; align-items: center; gap: 8px; }
.canvas-hyperlink-title { justify-content: flex-start; min-width: 0; height: 24px; padding: 0; }
.canvas-hyperlink-title :deep(svg) { flex-shrink: 0; }
.canvas-hyperlink-title :deep(span) { overflow: hidden; white-space: nowrap; text-overflow: ellipsis; }
.canvas-hyperlink-actions { display: flex; gap: 8px; }
.canvas-hyperlink-actions :deep(.ant-btn) { width: 24px; height: 24px; padding: 0; }
.canvas-hyperlink-popup-tip { grid-column: 1 / -1; max-height: 128px; overflow-y: auto; white-space: pre-wrap; overflow-wrap: anywhere; }
</style>
