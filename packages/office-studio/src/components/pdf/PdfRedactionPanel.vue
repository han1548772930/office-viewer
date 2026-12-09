<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Button, Empty, Pagination, Tooltip, theme } from 'antdv-next'
import { Trash2, X } from 'lucide-vue-next'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfRedactionMark } from './use-pdf-redactions.ts'

const props = defineProps<{ marks: readonly PdfRedactionMark[]; pages: readonly PdfPage[]; selected?: number; busy: boolean
  closeDisabled?: boolean; selectDisabled?: boolean; removeDisabled?: boolean }>()
const emit = defineEmits<{ select: [mark: PdfRedactionMark]; remove: [id: number]; close: [] }>()
const { token } = theme.useToken()
const size = 15
const page = ref(1)
const numbers = computed(() => new Map(props.pages.map(({ id }, index) => [id, index + 1])))
const visible = computed(() => props.marks.slice((page.value - 1) * size, page.value * size))
watch(() => props.marks.length, count => { page.value = Math.max(1, Math.min(page.value, Math.ceil(count / size))) })
watch([() => props.selected, () => props.marks], ([selected, marks]) => {
  const index = marks.findIndex(mark => mark.id === selected)
  if (index >= 0) page.value = Math.floor(index / size) + 1
})
</script>

<template>
  <aside class="pdf-redaction-panel" aria-label="PDF 脱敏标记">
    <header><span>脱敏标记 {{ marks.length }}</span>
      <Tooltip title="关闭脱敏标记"><Button size="small" type="text" aria-label="关闭脱敏标记" :disabled="closeDisabled" @click="emit('close')"><template #icon><X :size="15" /></template></Button></Tooltip>
    </header>
    <div class="pdf-redaction-rows">
      <Empty v-if="!marks.length" description="没有脱敏标记" />
      <ul v-else>
        <li v-for="(mark, index) in visible" :key="mark.id">
          <Button size="small" type="text" :disabled="busy || selectDisabled" :aria-pressed="selected === mark.id" @click="emit('select', mark)">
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
.pdf-redaction-rows { flex: 1 1 auto; min-height: 0; overflow: auto; }
.pdf-redaction-rows ul { padding: 4px; margin: 0; list-style: none; }
.pdf-redaction-rows li { display: flex; align-items: center; justify-content: space-between; min-height: 30px; border-block-end: 1px solid v-bind('token.colorBorderSecondary'); }
</style>
