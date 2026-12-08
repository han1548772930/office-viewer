<script setup lang="ts">
import { computed, nextTick, ref, watch } from 'vue'
import { Button, theme } from 'antdv-next'
import type { PdfPageLink } from '../../api/pdf-facade.ts'

const props = defineProps<{
  links: readonly PdfPageLink[]
  pageNumber?: (pageId: string) => number | undefined
  editable?: boolean
}>()
const emit = defineEmits<{ follow: [linkId: string, event: MouseEvent]; menu: [link: PdfPageLink, event: KeyboardEvent] }>()
const { token } = theme.useToken()
const index = ref(0)
const host = ref<HTMLElement>()
const link = computed(() => props.links[index.value])
const position = computed(() => {
  if (!link.value) return undefined
  const { x, y, width, height } = link.value.rectangle
  return { left: `${x * 100}%`, top: `${y * 100}%`, width: `${width * 100}%`, height: `${height * 100}%` }
})

const label = computed(() => {
  const target = link.value?.target
  if (target?.kind === 'uri') return target.url
  const page = target && props.pageNumber?.(target.pageId)
  return page ? `跳转到第 ${page} 页` : '跳转到链接页面'
})

watch(() => props.links, (_links, before) => {
  const id = before[index.value]?.id
  index.value = Math.max(0, props.links.findIndex(item => item.id === id))
})

function step(event: KeyboardEvent): void {
  if (!link.value || event.defaultPrevented || event.isComposing || event.altKey || event.ctrlKey || event.metaKey) return
  if (props.editable && (event.key === 'ContextMenu' || (event.shiftKey && event.key === 'F10'))) {
    emit('menu', link.value, event)
    return
  }
  if (event.key === 'ArrowDown' || event.key === 'ArrowRight') index.value = (index.value + 1) % props.links.length
  else if (event.key === 'ArrowUp' || event.key === 'ArrowLeft') index.value = (index.value + props.links.length - 1) % props.links.length
  else return
  event.preventDefault()
  void nextTick(() => host.value?.scrollIntoView({ block: 'nearest', inline: 'nearest' }))
}
</script>

<template>
  <span v-if="link" ref="host" class="pdf-page-link-focus" :style="position">
    <Button type="link" role="link" class="pdf-focusable-link" :aria-label="label" :title="label" :aria-keyshortcuts="editable ? 'Shift+F10' : undefined"
      @keydown="step" @click.stop="emit('follow', link.id, $event)" />
  </span>
</template>

<style scoped>
.pdf-page-link-focus { position: absolute; display: block; pointer-events: none; }
.pdf-focusable-link { position: absolute; inset: 0; width: 100%; height: 100%; min-width: 0; min-height: 0; padding: 0; border: 0; pointer-events: none; }
.pdf-focusable-link:focus-visible { outline: 2px solid v-bind('token.colorPrimary'); outline-offset: 1px; background: transparent; }
</style>
