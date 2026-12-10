<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Button, Empty, Pagination, Tooltip, theme } from 'antdv-next'
import { Trash2, X } from 'lucide-vue-next'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfRedactionMark } from './use-pdf-redactions.ts'
import { revealPdfPanelItem, usePdfPanelReveal } from './use-pdf-panel-reveal.ts'

const props = defineProps<{ marks: readonly PdfRedactionMark[]; pages: readonly PdfPage[]; selected?: number; busy: boolean
  interactionOwner?: unknown; revision?: number; interactionCurrent?: (owner: unknown, revision: number, pageId: string) => boolean
  currentPageId: string; navigationDisabled?: boolean; closeDisabled?: boolean; selectDisabled?: boolean; removeDisabled?: boolean }>()
const emit = defineEmits<{ select: [mark: PdfRedactionMark]; remove: [id: number]; close: [] }>()
const { token } = theme.useToken()
const size = 15
const page = ref(1)
const rows = ref<HTMLElement>()
const selectionReveal = usePdfPanelReveal(() => rows.value)
const numbers = computed(() => new Map(props.pages.map(({ id }, index) => [id, index + 1])))
const visible = computed(() => props.marks.slice((page.value - 1) * size, page.value * size))
watch(() => props.marks.length, count => { page.value = Math.max(1, Math.min(page.value, Math.ceil(count / size))) })
watch([() => props.selected, () => props.marks], ([selected, marks]) => {
  const index = marks.findIndex(mark => mark.id === selected)
  if (index >= 0) page.value = Math.floor(index / size) + 1
})
watch(() => props.interactionOwner, () => { page.value = 1; selectionReveal.cancel() }, { flush: 'sync' })
watch([() => props.selected, () => props.interactionOwner, visible, rows], ([id, owner], _previous, onCleanup) => {
  const mark = visible.value.find(mark => mark.id === id)
  if (!mark) return
  const revision = props.revision
  onCleanup(selectionReveal.cancel)
  void selectionReveal.reveal(() => props.interactionOwner === owner && props.selected === id && props.revision === revision
    && !props.busy && props.marks.includes(mark)
    && (revision === undefined || props.interactionCurrent?.(owner, revision, mark.pageId) !== false), element => {
    const row = Array.from(element.querySelectorAll<HTMLElement>('[data-pdf-redaction-id]'))
      .find(row => row.dataset.pdfRedactionId === String(id))
    if (row) revealPdfPanelItem(element, row)
  })
}, { immediate: true, flush: 'post' })
</script>

<template>
  <aside class="pdf-redaction-panel" aria-label="PDF 脱敏标记">
    <header><span>脱敏标记 {{ marks.length }}</span>
      <Tooltip title="关闭脱敏标记"><Button size="small" type="text" aria-label="关闭脱敏标记" :disabled="closeDisabled" @click="emit('close')"><template #icon><X :size="15" /></template></Button></Tooltip>
    </header>
    <div ref="rows" class="pdf-redaction-rows">
      <Empty v-if="!marks.length" description="没有脱敏标记" />
      <ul v-else>
        <li v-for="(mark, index) in visible" :key="mark.id" :data-pdf-redaction-id="mark.id">
          <Button size="small" type="text" :disabled="busy || selectDisabled || (navigationDisabled && mark.pageId !== currentPageId)" :aria-pressed="selected === mark.id" @click="emit('select', mark)">
            第 {{ numbers.get(mark.pageId) }} 页 · 标记 {{ (page - 1) * size + index + 1 }}
          </Button>
          <Tooltip title="移除标记"><Button size="small" type="text" danger :disabled="busy || removeDisabled" aria-label="移除标记" @click="emit('remove', mark.id)"><template #icon><Trash2 :size="14" /></template></Button></Tooltip>
        </li>
      </ul>
    </div>
    <Pagination v-if="marks.length > size" v-model:current="page" :total="marks.length" :page-size="size" size="small" simple :show-size-changer="false" />
  </aside>
</template>

<style scoped>
.pdf-redaction-panel { display: flex; flex: 0 0 clamp(180px, 20vw, 260px); flex-direction: column; min-width: 0; min-height: 0; border-inline-start: 1px solid v-bind('token.colorBorderSecondary'); background: v-bind('token.colorBgContainer'); }
.pdf-redaction-panel header { display: flex; align-items: center; justify-content: space-between; height: 34px; flex: none; padding-inline: 10px 6px; border-bottom: 1px solid v-bind('token.colorBorderSecondary'); color: v-bind('token.colorTextSecondary'); font-size: 12px; }
.pdf-redaction-rows { flex: 1 1 auto; min-height: 0; overflow: auto; overflow-anchor: none; overscroll-behavior: contain; }
.pdf-redaction-rows ul { padding: 4px; margin: 0; list-style: none; }
.pdf-redaction-rows li { display: flex; align-items: center; justify-content: space-between; min-height: 30px; border-block-end: 1px solid v-bind('token.colorBorderSecondary'); }
</style>
