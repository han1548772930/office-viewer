<script setup lang="ts">
import { PdfFieldKind } from '../../features/pdf/pdf-kinds.ts'
import { computed, useId } from 'vue'
import { Button, Form, FormItem, Select, Tooltip, theme } from 'antdv-next'
import { X } from 'lucide-vue-next'
import type { PdfFormField } from '../../api/pdf-facade.ts'

const props = defineProps<{ fields: readonly PdfFormField[]; selected?: PdfFormField; pageNumber: (id: string) => number | undefined
  reachable?: (field: PdfFormField) => boolean; closeDisabled?: boolean; selectDisabled?: boolean }>()
const emit = defineEmits<{ select: [id: string]; close: [] }>()
const { token } = theme.useToken()
const fieldSelectId = useId()
const kindLabels: Record<PdfFormField['kind'], string> = { text: '文本', checkbox: '复选框', radio: '单选按钮', dropdown: '下拉框', list: '列表框' }
const choices = computed(() => props.fields.map(field => ({ value: field.id, disabled: props.reachable?.(field) === false,
  label: `${field.label || field.name || kindLabels[field.kind]} · 第 ${props.pageNumber(field.pageId) ?? '?'} 页` })))
</script>

<template>
  <aside class="pdf-form-panel" aria-label="PDF 表单属性">
    <header><span>表单属性</span><Tooltip title="关闭表单属性"><Button type="text" size="small" aria-label="关闭表单属性" :disabled="closeDisabled" @click="emit('close')"><template #icon><X :size="15" /></template></Button></Tooltip></header>
    <Form class="pdf-form-properties" layout="vertical">
      <FormItem label="表单字段" :html-for="fieldSelectId"><Select :id="fieldSelectId" :value="selected?.id" :options="choices" :disabled="selectDisabled" :virtual="choices.length > 80" placeholder="选择字段" show-search option-filter-prop="label" @update:value="value => emit('select', String(value))" /></FormItem>
    </Form>
    <dl v-if="selected" class="pdf-field-details">
      <dt>名称</dt><dd>{{ selected.name || '—' }}</dd>
      <dt>导出映射名</dt><dd>{{ selected.mappingName || '—' }}</dd>
      <dt>禁止导出</dt><dd>{{ selected.noExport ? '是' : '否' }}</dd>
      <dt>类型</dt><dd>{{ kindLabels[selected.kind] }}</dd>
      <dt>控件逆时针旋转</dt><dd>{{ selected.widgetRotation ?? 0 }}°</dd>
      <template v-if="selected.kind !== PdfFieldKind.CHECKBOX && selected.kind !== PdfFieldKind.RADIO">
        <dt>文本对齐</dt><dd>{{ ['左对齐', '居中', '右对齐'][selected.quadding ?? 0] }}</dd>
      </template>
      <template v-if="selected.kind === PdfFieldKind.RADIO">
        <dt>同值联动</dt><dd>{{ selected.radiosInUnison ? '是' : '否' }}</dd>
      </template>
      <template v-if="selected.kind === PdfFieldKind.TEXT || selected.kind === PdfFieldKind.DROPDOWN && selected.editable">
        <dt>禁用拼写检查</dt><dd>{{ selected.doNotSpellCheck ? '是' : '否' }}</dd>
      </template>
      <dt>必填</dt><dd>{{ selected.required ? '是' : '否' }}</dd>
      <dt>只读</dt><dd>{{ selected.readOnly ? '是' : '否' }}</dd>
      <template v-if="selected.kind === PdfFieldKind.TEXT">
        <dt>最多字符数</dt><dd>{{ selected.maxLength ?? '不限' }}</dd>
        <dt>多行</dt><dd>{{ selected.multiline ? '是' : '否' }}</dd>
        <dt>按字符分格</dt><dd>{{ selected.comb ? '是' : '否' }}</dd>
        <dt>禁止滚动</dt><dd>{{ selected.doNotScroll ? '是' : '否' }}</dd>
        <dt>密码字段</dt><dd>{{ selected.password ? '是' : '否' }}</dd>
      </template>
      <template v-if="selected.kind === PdfFieldKind.DROPDOWN || selected.kind === PdfFieldKind.LIST">
        <dt>允许多选</dt><dd>{{ selected.multiSelect ? '是' : '否' }}</dd>
        <dt>允许输入</dt><dd>{{ selected.editable ? '是' : '否' }}</dd>
        <dt>选择后立即提交</dt><dd>{{ selected.commitOnSelection ? '是' : '否' }}</dd>
        <dt>按显示名称排序</dt><dd>{{ selected.sortOptions ? '是' : '否' }}</dd>
        <template v-if="selected.topIndex !== undefined"><dt>首个可见项</dt><dd>{{ selected.topIndex + 1 }}</dd></template>
      </template>
    </dl>
  </aside>
</template>

<style scoped>
.pdf-form-panel { flex: 0 0 clamp(170px, 19vw, 260px); min-width: 0; background: v-bind('token.colorBgContainer'); border-inline-start: 1px solid v-bind('token.colorBorderSecondary'); overflow: auto; }
.pdf-form-panel > header { display: flex; height: 34px; align-items: center; justify-content: space-between; gap: 4px; padding-inline: 10px 6px; border-bottom: 1px solid v-bind('token.colorBorderSecondary'); color: v-bind('token.colorTextSecondary'); font-size: 12px; }
.pdf-form-properties { padding: 9px 10px 0; }
.pdf-field-details { margin: 0; padding: 0 10px 12px; display: grid; grid-template-columns: minmax(0, .9fr) minmax(0, 1fr); gap: 6px 9px; font-size: 12px; }
.pdf-field-details dt { color: v-bind('token.colorTextSecondary'); }
.pdf-field-details dd { margin: 0; overflow-wrap: anywhere; }
</style>
