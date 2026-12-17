<script setup lang="ts">
import { PdfFieldKind } from '../../features/pdf/pdf-kinds.ts'
import { computed, ref, useId, watch } from 'vue'
import { Alert, Button, Checkbox, Form, FormItem, Input, InputNumber, Modal, Select, Space } from 'antdv-next'
import { Plus } from 'lucide-vue-next'
import type { PdfFormDesignField, PdfFormKind, PdfFormValue } from '../../api/pdf-facade.ts'
import type { PdfFormDesignDraft } from './use-pdf-form-design.ts'

const props = defineProps<{ draft?: PdfFormDesignDraft; open: boolean; busy: boolean; error: string }>()
const emit = defineEmits<{ submit: [field: PdfFormDesignField]; addPlacement: []; close: []; closed: [] }>()
const id = useId()
const labels: Record<PdfFormKind, string> = { text: '文本字段', checkbox: '复选框', radio: '单选组', dropdown: '下拉框', list: '列表框' }
const kind = computed(() => props.draft?.kind)
const choice = computed(() => kind.value === PdfFieldKind.DROPDOWN || kind.value === PdfFieldKind.LIST)
const rotations = [0, 90, 180, 270].map(value => ({ value, label: `${value}°` }))
const alignments = ['左对齐', '居中', '右对齐'].map((label, value) => ({ label, value }))
const defaults = () => ({ widgetRotation: undefined as 0 | 90 | 180 | 270 | undefined,
  quadding: undefined as 0 | 1 | 2 | undefined, name: '', label: '', mappingName: '', required: false, noExport: false, readOnly: false, multiline: false, comb: false, maxLength: null as number | null,
  radiosInUnison: false, doNotSpellCheck: false, doNotScroll: false, password: false, commitOnSelection: false, sortOptions: false, radioValues: [] as string[],
  editable: false, multiSelect: false, noToggleToOff: false, text: '', checked: false, onValue: 'Yes', radio: undefined as string | undefined,
  exportValue: '', radioExports: [] as string[], options: '', choices: [] as string[], firstRow: null as number | null })
const fields = ref(defaults())
const validation = ref(''), composing = ref(false)
const radioValues = computed(() => fields.value.radioValues.map(value => value.trim()))
const radioOptions = computed(() => [...new Set(radioValues.value.filter(Boolean))].map(value => ({ value, label: value })))
watch(radioOptions, options => {
  if (!options.some(option => option.value === fields.value.radio)) fields.value.radio = undefined
})
const parsed = computed(() => fields.value.options.split(/\r?\n/u).filter(line => line.trim()).map(line => {
  const tab = line.indexOf('\t')
  const value = (tab < 0 ? line : line.slice(0, tab)).trim()
  return { value, label: (tab < 0 ? value : line.slice(tab + 1).trim()) || value }
}))
watch(() => props.draft?.id, () => { fields.value = { ...defaults(), name: props.draft?.name ?? '',
  radioValues: props.draft?.widgets.map(widget => widget.onValue ?? '') ?? [] }; validation.value = ''; composing.value = false }, { immediate: true })

// Reopening the same draft to place another widget retains any edited state names.
watch(() => props.draft?.widgets, widgets => {
  if (!widgets || props.draft?.kind !== PdfFieldKind.RADIO) return
  const previous = fields.value.radioValues
  fields.value.radioValues = widgets.map((widget, index) => previous[index] ?? widget.onValue ?? '')
  fields.value.radioExports = widgets.map((widget, index) => fields.value.radioExports[index] ?? widget.exportValue ?? '')
})
function selectDefault(value: unknown): void {
  fields.value.choices = typeof value === 'string' ? [value] : Array.isArray(value) ? value.map(String) : []
}

function confirm(): void {
  const design = props.draft, draft = fields.value
  if (!props.open || !design?.widgets.length || props.busy || composing.value) return
  validation.value = ''
  const name = draft.name.trim()
  if (!name || name.includes('.')) { validation.value = '请输入有效且不含句点的字段名。'; return }
  let widgets = design.widgets, defaultValue: PdfFormValue | undefined
  let options: PdfFormDesignField['options']
  if (design.kind === PdfFieldKind.TEXT) {
    if (draft.comb && draft.maxLength === null) { validation.value = '按字符分格需要设置最大字符数。'; return }
    if (draft.maxLength !== null && (!Number.isSafeInteger(draft.maxLength) || draft.maxLength < 1 || draft.maxLength > 65536
      || Array.from(draft.text).length > draft.maxLength)) { validation.value = '文本默认值必须符合最大字符数。'; return }
    if (!draft.password) defaultValue = { kind: 'text', text: draft.text }
  } else if (design.kind === PdfFieldKind.CHECKBOX) {
    const onValue = draft.onValue.trim()
    if (!onValue || onValue === 'Off') { validation.value = '请输入有效的复选框选中状态。'; return }
    const exportValue = draft.exportValue.trim()
    widgets = widgets.map(widget => ({ ...widget, onValue, ...(exportValue && { exportValue }) }))
    defaultValue = { kind: 'button', name: draft.checked ? onValue : null }
  } else if (design.kind === PdfFieldKind.RADIO) {
    const states = radioValues.value
    if (states.length !== widgets.length || states.some(state => !state || state === 'Off')) {
      validation.value = '每个单选按钮需要有效的选中状态。'; return
    }
    if (!draft.radiosInUnison && new Set(states).size !== states.length) {
      validation.value = '重复选中状态需要启用同值联动。'; return
    }
    const linked = new Map<string, string>()
    for (const [index, state] of states.entries()) {
      const value = draft.radioExports[index]?.trim() || state
      if (linked.has(state) && linked.get(state) !== value) { validation.value = '联动的选项需要相同的导出值。'; return }
      linked.set(state, value)
    }
    widgets = widgets.map((widget, index) => {
      const exportValue = draft.radioExports[index]?.trim()
      return { ...widget, onValue: states[index]!, ...(exportValue && { exportValue }) }
    })
    defaultValue = { kind: 'button', name: draft.radio ?? (draft.noToggleToOff ? radioOptions.value[0]?.value ?? null : null) }
  } else {
    options = parsed.value
    if (!options.length || options.length > 1024 || options.some(item => !item.value) || new Set(options.map(item => item.value)).size !== options.length) {
      validation.value = '请输入不重复的选项值。'; return
    }
    if (design.kind === PdfFieldKind.LIST && draft.firstRow !== null && (!Number.isInteger(draft.firstRow) || draft.firstRow < 1 || draft.firstRow > options.length)) {
      validation.value = '首个可见项超出列表范围。'; return
    }
    const values = draft.choices.filter(value => options?.some(item => item.value === value))
    defaultValue = { kind: 'choice', values: design.kind === PdfFieldKind.LIST && draft.multiSelect ? values : values.slice(0, 1) }
  }
  if (draft.widgetRotation !== undefined) widgets = widgets.map(widget => ({ ...widget, widgetRotation: draft.widgetRotation }))
  emit('submit', { id: design.id, name, label: draft.label.trim() || name, widgets, kind: design.kind,
    ...(draft.quadding !== undefined && (design.kind === PdfFieldKind.TEXT || choice.value) ? { quadding: draft.quadding } : {}),
    ...(draft.mappingName.trim() ? { mappingName: draft.mappingName.trim() } : {}),
    required: draft.required, noExport: draft.noExport, readOnly: draft.readOnly, defaultValue,
    ...(design.kind === PdfFieldKind.TEXT && draft.password ? { password: true } : {}),
    ...(design.kind === PdfFieldKind.TEXT && draft.doNotScroll ? { doNotScroll: true } : {}),
    ...(choice.value && draft.commitOnSelection ? { commitOnSelection: true } : {}),
    ...(choice.value && draft.sortOptions ? { sortOptions: true } : {}),
    ...(design.kind === PdfFieldKind.LIST && draft.firstRow !== null ? { topIndex: draft.firstRow - 1 } : {}),
    ...(design.kind === PdfFieldKind.TEXT ? { multiline: draft.multiline, comb: draft.comb, ...(draft.maxLength === null ? {} : { maxLength: draft.maxLength }) } : {}),
    ...(design.kind === PdfFieldKind.RADIO ? { noToggleToOff: draft.noToggleToOff, radiosInUnison: draft.radiosInUnison } : {}),
    ...((design.kind === PdfFieldKind.TEXT || design.kind === PdfFieldKind.DROPDOWN && draft.editable) && draft.doNotSpellCheck ? { doNotSpellCheck: true } : {}),
    ...(design.kind === PdfFieldKind.DROPDOWN ? { editable: draft.editable } : {}), ...(design.kind === PdfFieldKind.LIST ? { multiSelect: draft.multiSelect } : {}),
    ...(options ? { options } : {}) })
}
</script>

<template>
  <Modal :open="open" :title="kind ? `添加${labels[kind]}` : '添加字段'" width="min(510px, calc(100vw - 24px))" :mask="{ closable: false }"
    :focusable="{ focusTriggerAfterClose: false }" :keyboard="!composing" :closable="{ afterClose: () => emit('closed'), disabled: composing }"
    destroy-on-hidden @cancel="emit('close')">
    <Form v-if="draft" layout="vertical" :model="fields" :disabled="busy" @submit.prevent="confirm" @compositionstart="composing = true" @compositionend="composing = false">
      <FormItem label="字段名" required><Input v-model:value="fields.name" aria-label="字段名" :maxlength="1024" /></FormItem>
      <FormItem label="导出映射名"><Input v-model:value="fields.mappingName" aria-label="导出映射名" :maxlength="1024" :placeholder="fields.name" /></FormItem>
      <FormItem label="显示名称"><Input v-model:value="fields.label" aria-label="显示名称" :maxlength="1024" /></FormItem>
      <Space wrap>
        <FormItem label="控件逆时针旋转" :html-for="`${id}-rotation`">
          <Select :id="`${id}-rotation`" v-model:value="fields.widgetRotation" :options="rotations" placeholder="随放置页面" allow-clear :virtual="false" />
        </FormItem>
        <FormItem v-if="kind === PdfFieldKind.TEXT || choice" label="文本对齐" :html-for="`${id}-alignment`">
          <Select :id="`${id}-alignment`" v-model:value="fields.quadding" :options="alignments" placeholder="继承表单" allow-clear :virtual="false" />
        </FormItem>
      </Space>
      <Space wrap>
        <FormItem><Checkbox v-model:checked="fields.required">必填</Checkbox></FormItem>
        <FormItem><Checkbox v-model:checked="fields.readOnly">只读</Checkbox></FormItem>
        <FormItem><Checkbox v-model:checked="fields.noExport">提交时排除</Checkbox></FormItem>
      </Space>
      <template v-if="kind === PdfFieldKind.TEXT">
        <FormItem><Checkbox v-model:checked="fields.password" :disabled="fields.multiline || fields.comb || !!fields.text">密码字段（仅遮蔽输入，不加密文件）</Checkbox></FormItem>
        <FormItem><Checkbox v-model:checked="fields.multiline" :disabled="fields.comb || fields.password">多行</Checkbox></FormItem>
        <FormItem label="最大字符数"><InputNumber v-model:value="fields.maxLength" :min="1" :max="65536" :precision="0" aria-label="最大字符数" /></FormItem>
        <FormItem><Checkbox v-model:checked="fields.comb" :disabled="fields.multiline || fields.password">按字符分格</Checkbox></FormItem>
        <FormItem><Checkbox :checked="fields.doNotScroll || fields.comb" :disabled="fields.comb" @update:checked="fields.doNotScroll = $event">禁止滚动</Checkbox></FormItem>
        <FormItem v-if="!fields.password" label="默认值"><Input.TextArea v-if="fields.multiline" v-model:value="fields.text" :rows="2" :maxlength="65536" aria-label="默认值" />
          <Input v-else v-model:value="fields.text" aria-label="默认值" :maxlength="65536" /></FormItem>
      </template>
      <template v-else-if="kind === PdfFieldKind.CHECKBOX">
        <FormItem label="选中状态"><Input v-model:value="fields.onValue" aria-label="选中状态" :maxlength="1024" /></FormItem>
        <FormItem label="导出值"><Input v-model:value="fields.exportValue" aria-label="导出值" :placeholder="fields.onValue" :maxlength="65536" /></FormItem>
        <FormItem><Checkbox v-model:checked="fields.checked">默认勾选</Checkbox></FormItem>
      </template>
      <template v-else-if="kind === PdfFieldKind.RADIO">
        <Space v-for="(_, index) in fields.radioValues" :key="index" wrap>
          <FormItem :label="`选项 ${index + 1} 选中状态`">
            <Input v-model:value="fields.radioValues[index]" :aria-label="`选项 ${index + 1} 选中状态`" :maxlength="1024" />
          </FormItem>
          <FormItem :label="`选项 ${index + 1} 导出值`">
            <Input v-model:value="fields.radioExports[index]" :placeholder="fields.radioValues[index]" :aria-label="`选项 ${index + 1} 导出值`" :maxlength="65536" />
          </FormItem>
        </Space>
        <FormItem><Checkbox v-model:checked="fields.radiosInUnison">同值联动</Checkbox></FormItem>
        <FormItem label="默认项" :html-for="`${id}-radio`"><Select :id="`${id}-radio`" v-model:value="fields.radio" :options="radioOptions"
          :virtual="radioOptions.length > 80" allow-clear /></FormItem>
        <FormItem><Checkbox v-model:checked="fields.noToggleToOff">必须保留一个选中项</Checkbox></FormItem>
      </template>
      <template v-else-if="choice">
        <FormItem><Checkbox v-model:checked="fields.commitOnSelection">选择后立即提交字段值</Checkbox></FormItem>
        <FormItem><Checkbox v-model:checked="fields.sortOptions">写入时按显示名称升序排列</Checkbox></FormItem>
        <FormItem label="选项"><Input.TextArea v-model:value="fields.options" :rows="3" :maxlength="65536" aria-label="选项"
          aria-description="每行一个选项，制表符可分隔选项值和标签。" /></FormItem>
        <FormItem v-if="kind === PdfFieldKind.DROPDOWN"><Checkbox v-model:checked="fields.editable">允许输入其他值</Checkbox></FormItem>
        <FormItem v-if="kind === PdfFieldKind.LIST"><Checkbox v-model:checked="fields.multiSelect">允许多选</Checkbox></FormItem>
        <FormItem v-if="kind === PdfFieldKind.LIST" label="首个可见项">
          <InputNumber v-model:value="fields.firstRow" :min="1" :max="parsed.length || 1" :disabled="!parsed.length" :precision="0" aria-label="首个可见项" />
        </FormItem>
        <FormItem label="默认值" :html-for="`${id}-choices`"><Select :id="`${id}-choices`" :options="parsed" :virtual="parsed.length > 80" allow-clear
          :value="kind === PdfFieldKind.LIST && fields.multiSelect ? fields.choices : fields.choices[0]" :mode="kind === PdfFieldKind.LIST && fields.multiSelect ? 'multiple' : undefined" @update:value="selectDefault" /></FormItem>
      </template>
      <FormItem v-if="kind === PdfFieldKind.TEXT || kind === PdfFieldKind.DROPDOWN && fields.editable">
        <Checkbox v-model:checked="fields.doNotSpellCheck">禁用拼写检查</Checkbox>
      </FormItem>
      <Alert v-if="validation || error" type="error" :title="validation || error" show-icon />
    </Form>
    <template #footer>
      <Space wrap>
        <span v-if="draft" role="status">{{ draft.widgets.length }} 个位置</span>
        <Button :disabled="composing || busy || !draft || draft.widgets.length >= 1024" @click="emit('addPlacement')">
          <template #icon><Plus :size="15" /></template>{{ kind === PdfFieldKind.RADIO ? '添加单选项' : '增加位置' }}
        </Button>
        <Button :disabled="composing" @click="emit('close')">{{ busy ? '取消处理' : '取消' }}</Button>
        <Button type="primary" :loading="busy" :disabled="composing" @click="confirm">创建字段</Button>
      </Space>
    </template>
  </Modal>
</template>
