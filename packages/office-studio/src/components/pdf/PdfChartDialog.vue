<script setup lang="ts">
import { Alert, Form, FormItem, Input, Modal, Select, TextArea } from 'antdv-next'
import { ref, watch } from 'vue'
import { pdfChartFromTsv, pdfChartTsv, type PdfChartData, type PdfChartKind } from '../../features/pdf/pdf-chart.ts'

const props = defineProps<{ request?: Readonly<{ chart?: PdfChartData }>; error?: string; locked?: boolean }>()
const emit = defineEmits<{ apply: [data: PdfChartData]; close: []; closed: [] }>()
const kind = ref<PdfChartKind>('column')
const title = ref('')
const data = ref('')
const warning = ref('')
const composing = ref(false)
const types = [{ value: 'column', label: '柱状图' }, { value: 'line', label: '折线图' }, { value: 'pie', label: '饼图' }]

watch(() => props.request, request => {
  const chart = request?.chart
  kind.value = chart?.kind ?? 'column'
  title.value = chart?.title ?? ''
  data.value = chart ? pdfChartTsv(chart) : '分类\t系列 1\n一月\t12\n二月\t18\n三月\t15'
  warning.value = ''
  composing.value = false
})

function apply(): void {
  if (composing.value || props.locked || !props.request) return
  try { emit('apply', pdfChartFromTsv(kind.value, title.value, data.value, props.request.chart?.series)) }
  catch (reason) { warning.value = reason instanceof Error ? reason.message : '图表数据无效。' }
}
</script>

<template>
  <Modal :open="!!request" :title="request?.chart ? '编辑图表数据' : '插入图表'" :width="490"
    :focusable="{ focusTriggerAfterClose: false }" :closable="{ afterClose: () => emit('closed'), disabled: composing }"
    :ok-text="request?.chart ? '保存' : '插入'" cancel-text="取消" :keyboard="!composing" :mask="{ closable: false }"
    :ok-button-props="{ disabled: composing || locked }" @ok="apply" @cancel="emit('close')">
    <Form layout="vertical" @finish="apply" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem label="图表类型" name="kind"><Select v-model:value="kind" :options="types" /></FormItem>
      <FormItem label="图表标题" name="title"><Input v-model:value="title" :maxlength="256" /></FormItem>
      <FormItem label="图表数据" name="data" extra="首行填写系列名称，后续每行填写一个分类。可从工作表粘贴制表符分列的数据。">
        <TextArea v-model:value="data" :rows="7" :maxlength="32768" />
      </FormItem>
    </Form>
    <Alert v-if="warning || error" :message="warning || error" type="error" show-icon />
  </Modal>
</template>
