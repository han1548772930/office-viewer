<script setup lang="ts">
import { Alert, Button, Empty, Listy, Modal, Popconfirm, Space } from 'antdv-next'
import { computed, onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import type { FPdf } from '../../api/pdf-facade.ts'
import type { SyncVersion, SyncVersionPage } from '../../features/collaboration/office-server-protocol.ts'
import PdfPageCanvas from './PdfPageCanvas.vue'
import { createPdfRasterQueue } from './pdf-raster-queue.ts'

const props = defineProps<{
  open: boolean
  owner?: object
  locale: string
  currentRevision: number
  canRestore: boolean
  load: (beforeRevision?: number, signal?: AbortSignal) => Promise<SyncVersionPage>
  preview: (revision: number, signal?: AbortSignal) => Promise<{ pdf: FPdf; dispose(): void }>
  restore: (revision: number, signal?: AbortSignal) => Promise<number>
}>()
const emit = defineEmits<{ close: []; closed: [] }>()
const rows = shallowRef<readonly SyncVersion[]>([])
const hasMore = ref(false)
const error = ref('')
const busy = ref(false)
const picked = ref<number>()
const page = ref(0)
const version = shallowRef<{ pdf: FPdf; dispose(): void }>()
const queue = createPdfRasterQueue()
const date = computed(() => new Intl.DateTimeFormat(props.locale, { dateStyle: 'medium', timeStyle: 'short' }))
const previewPages = computed(() => version.value?.pdf.can('view') ? version.value.pdf.getPages() : [])
const frame = computed(() => previewPages.value[page.value])
const geometry = computed(() => {
  const item = frame.value
  if (!item) return undefined
  const [width, height] = item.rotation % 180 === 0 ? [item.width, item.height] : [item.height, item.width]
  const scale = Math.min(390 / width, 510 / height, 1)
  return { width: width * scale, height: height * scale }
})
let task: AbortController | undefined

function clearPreview(): void {
  version.value?.dispose()
  version.value = undefined
  page.value = 0
}

async function run(action: (signal: AbortSignal) => Promise<void>): Promise<void> {
  task?.abort()
  const owner = new AbortController()
  task = owner
  busy.value = true
  error.value = ''
  try { await action(owner.signal) }
  catch (reason) {
    if (!owner.signal.aborted) error.value = reason instanceof Error ? reason.message : '读取 PDF 版本失败。'
  } finally { if (task === owner) { task = undefined; busy.value = false } }
}

function list(before?: number): Promise<void> {
  return run(async signal => {
    const result = await props.load(before, signal)
    signal.throwIfAborted()
    rows.value = before === undefined ? result.versions : [...rows.value, ...result.versions]
    hasMore.value = result.hasMore
  })
}

function preview(revision: number): Promise<void> {
  return run(async signal => {
    picked.value = revision
    clearPreview()
    const next = await props.preview(revision, signal)
    if (signal.aborted) { next.dispose(); return }
    version.value = next
  })
}

function restore(): Promise<void> {
  return run(async signal => {
    if (!props.canRestore || picked.value === undefined || picked.value === props.currentRevision) return
    await props.restore(picked.value, signal)
    signal.throwIfAborted()
    emit('close')
  })
}

watch([() => props.open, () => props.owner], ([open]) => {
  task?.abort()
  task = undefined
  busy.value = false
  clearPreview()
  rows.value = []; hasMore.value = false; picked.value = undefined; error.value = ''
  if (open) void list()
}, { immediate: true, flush: 'sync' })
onBeforeUnmount(() => { task?.abort(); clearPreview() })
</script>

<template>
  <Modal :open="open" title="PDF 版本历史" :width="840" :footer="null"
    :focusable="{ focusTriggerAfterClose: false }" :closable="{ afterClose: () => emit('closed') }" @cancel="emit('close')">
    <Alert v-if="error" type="error" :message="error" show-icon />
    <div class="pdf-history">
      <section aria-label="版本列表" class="pdf-history-rows">
        <Listy v-if="rows.length" :items="rows" row-key="revision" :row-hoverable="false">
          <template #itemRender="item">
            <Button block type="text" :aria-pressed="item.revision === picked" :disabled="busy"
              @click="preview(item.revision)">
              版本 {{ item.revision }} · {{ date.format(item.timestamp) }}
            </Button>
          </template>
        </Listy>
        <Empty v-else-if="!busy" description="没有版本记录" />
        <Button v-if="hasMore" :loading="busy" @click="list(rows.at(-1)?.revision)">加载更多</Button>
      </section>
      <section aria-label="版本预览" class="pdf-history-preview" :aria-busy="busy">
        <template v-if="frame && geometry && version">
          <PdfPageCanvas :key="version.pdf.getId() + ':' + frame.id" :pdf="version.pdf" :page="frame"
            :revision="version.pdf.getRevision()" :width="geometry.width" :height="geometry.height" :queue="queue" />
          <Space>
            <Button :disabled="page === 0" @click="page--">上一页</Button>
            <output>{{ page + 1 }} / {{ previewPages.length }}</output>
            <Button :disabled="page + 1 === previewPages.length" @click="page++">下一页</Button>
          </Space>
        </template>
      </section>
    </div>
    <Popconfirm v-if="canRestore" title="将所选 PDF 版本恢复为新版本？" ok-text="恢复" cancel-text="取消" @confirm="restore">
      <Button type="primary" :loading="busy" :disabled="picked === undefined || picked === currentRevision || !version">恢复所选版本</Button>
    </Popconfirm>
  </Modal>
</template>

<style scoped>
.pdf-history { display: grid; grid-template-columns: minmax(11rem, 33%) minmax(0, 1fr); gap: 12px; margin-block: 12px; }
.pdf-history-rows { max-height: 540px; overflow: auto; }
.pdf-history-rows :deep(.ant-btn) { justify-content: flex-start; }
.pdf-history-preview { min-height: 240px; overflow: auto; display: grid; justify-items: center; align-content: start; gap: 12px; }
@media (max-width: 640px) { .pdf-history { grid-template-columns: minmax(0, 1fr); } .pdf-history-rows { max-height: 165px; } }
</style>
