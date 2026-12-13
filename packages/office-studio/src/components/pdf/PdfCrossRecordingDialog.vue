<script setup lang="ts">
import { Alert, Form, FormItem, Modal, Select } from 'antdv-next'
import { computed, ref, useId, watch } from 'vue'
import type { PdfRecordingMapping, PdfRecordingSource } from '../../features/pdf/pdf-cross-recording.ts'
import type { PdfFormField } from '../../features/pdf/pdf-form-model.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { FPdf } from '../../api/pdf-facade.ts'

const props = defineProps<{ pdf: FPdf; sources?: readonly PdfRecordingSource[]; pages: readonly PdfPage[]; fields: readonly PdfFormField[]; locked: boolean }>()
const emit = defineEmits<{ replay: [source: PdfRecordingSource, mapping: PdfRecordingMapping]; close: []; closed: [] }>()
const id = useId(), selected = ref<string>(), pages = ref<string[]>([]), fields = ref<string[]>([])
const source = computed(() => props.sources?.find(item => item.unitId === selected.value))
const objects = ref<string[]>([])
const layers = { link: '链接', annotation: '批注', content: '正文对象' }
watch(pages, () => { objects.value = [] }, { deep: true, flush: 'sync' })
const candidates = computed(() => {
  const take = source.value
  if (!take || props.locked) return []
  return take.objects.map(ref => {
    const pageId = pages.value[take.pages.indexOf(ref.pageId)]
    if (!pageId || !props.pages.some(page => page.id === pageId)) return []
    try {
      if (ref.layer === 'link') return props.pdf.getLinks(pageId).map(item => ({ label: item.id, value: item.id }))
      const entries = ref.layer === 'annotation' ? props.pdf.getAnnotations(pageId).filter(item => !item.readOnly) : props.pdf.getContentObjects(pageId)
      return entries.filter(item => !item.locked && item.visible !== false).map(item => ({ label: `${item.kind} · ${item.id}`, value: item.id }))
    } catch { return [] }
  })
})
const choices = computed(() => props.sources?.map(item => ({ label: `${item.name} · ${item.stepCount} 步（${item.unitId}）`, value: item.unitId })))
const targets = computed(() => props.pages.map((page, i) => ({ label: `第 ${i + 1} 页`, value: page.id })))
const widgets = computed(() => Array.from(new Map(props.fields.filter(f => !f.password && !f.noExport && !f.readOnly)
  .map(f => [f.fieldId, { label: f.label || f.name || f.fieldId, value: f.fieldId }])).values()))
watch(() => props.sources, items => { selected.value = items?.length === 1 ? items[0]?.unitId : undefined }, { immediate: true })
watch(source, () => { pages.value = []; fields.value = [] }, { flush: 'sync' })
function mapped(ids: readonly string[], values: string[]) {
  return ids.every((_, i) => !!values[i]) && new Set(values).size === ids.length
}
const ready = computed(() => {
  const take = source.value
  if (props.locked || !take || !mapped(take.pages, pages.value) || !mapped(take.fields, fields.value)) return false
  return take.objects.every((_, i) => candidates.value[i]?.some(item => item.value === objects.value[i]))
    && new Set(take.objects.map((ref, i) => JSON.stringify([ref.pageId, ref.layer, objects.value[i]]))).size === take.objects.length
})
function replay() {
  if (!source.value || !ready.value) return
  emit('replay', source.value, { pages: Object.fromEntries(source.value.pages.map((key, i) => [key, pages.value[i]!])),
    objects: Object.fromEntries(source.value.objects.map((ref, i) => [ref.key, objects.value[i]!])),
    fields: Object.fromEntries(source.value.fields.map((key, i) => [key, fields.value[i]!])) })
}
</script>

<template>
  <Modal :open="!!sources" title="从其他 PDF 回放" ok-text="开始回放" cancel-text="取消" destroy-on-hidden
    :ok-button-props="{ disabled: !ready }" :focusable="{ focusTriggerAfterClose: false }" :closable="{ afterClose: () => emit('closed') }"
    @cancel="emit('close')" @ok="replay">
    <Alert v-if="!sources?.length" type="info" title="请先在同一工作区的其他 PDF 中录制编辑步骤并停止录制。" show-icon />
    <Form v-else layout="vertical" @submit.prevent>
      <FormItem label="录制来源" :html-for="id"><Select :id="id" v-model:value="selected" :options="choices" /></FormItem>
      <template v-if="source">
        <p>每个来源页和字段分别指定一个目标。编辑按录制顺序生效，可逐步撤销。</p>
        <FormItem v-for="(key, i) in source.pages" :key="`page-${key}`" :label="`来源页 ${key} 的目标页`" :html-for="`${id}-page-${i}`">
          <Select :id="`${id}-page-${i}`" v-model:value="pages[i]" :options="targets" />
        </FormItem>
        <FormItem v-for="(entry, i) in source.objects" :key="entry.key" :label="`${entry.pageId} · ${layers[entry.layer]} ${entry.id} 的目标`" :html-for="`${id}-object-${i}`">
          <Select :id="`${id}-object-${i}`" v-model:value="objects[i]" :options="candidates[i]" :disabled="!candidates[i]?.length" />
        </FormItem>
        <FormItem v-for="(key, i) in source.fields" :key="`field-${key}`" :label="`来源字段 ${key} 的目标字段`" :html-for="`${id}-field-${i}`">
          <Select :id="`${id}-field-${i}`" v-model:value="fields[i]" :options="widgets" />
        </FormItem>
      </template>
    </Form>
  </Modal>
</template>
