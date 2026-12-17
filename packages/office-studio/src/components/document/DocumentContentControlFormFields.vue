<script setup lang="ts">
import { DocControlType } from '../../domain/document-kinds'
import { Checkbox, ColorPicker, FormItem, Input, InputNumber, Select } from 'antdv-next'
import type { DocumentContentControl, DocumentTextFormComb, DocumentTextFormFormat } from '../../domain/model'
import type { ContentControlPatch } from '../../features/document/services/content-controls'

const props = defineProps<{ control: Partial<DocumentContentControl>; readOnly?: boolean }>()
const emit = defineEmits<{ patch: [value: ContentControlPatch] }>()
const formats = [
  { value: 'none', label: '无格式限制' }, { value: 'digit', label: '数字' }, { value: 'letter', label: '字母' },
  { value: 'mask', label: '掩码' }, { value: 'regExp', label: '正则表达式' },
]
function form(patch: NonNullable<DocumentContentControl['form']>) {
  if (!props.readOnly) emit('patch', { form: { ...props.control.form, ...patch } })
}
function textForm(patch: NonNullable<DocumentContentControl['textForm']>) {
  if (!props.readOnly) emit('patch', { textForm: { ...props.control.textForm, ...patch } })
}
function format(patch: Partial<DocumentTextFormFormat>) {
  textForm({ format: { type: 'none', ...props.control.textForm?.format, ...patch } })
}
function formatType(value: unknown) {
  const type = value as DocumentTextFormFormat['type']
  format({ type, value: type === 'mask' ? 'X' : type === 'regExp' ? '.' : undefined })
}
function comb(patch: Partial<DocumentTextFormComb>) { textForm({ comb: { ...props.control.textForm?.comb, ...patch } }) }
function setComb(enabled: boolean) {
  if (props.readOnly) return
  const maximum = props.control.textForm?.maxCharacters
  emit('patch', { ...(enabled ? { multiLine: false } : {}), textForm: { ...props.control.textForm,
    ...(enabled && (!maximum || maximum < 1 || maximum > 1000) ? { maxCharacters: 10 } : {}),
    comb: enabled ? props.control.textForm?.comb ?? { widthRule: 'auto' } : undefined } })
}
function combBorder(patch: NonNullable<DocumentTextFormComb['border']>) { comb({ border: { ...props.control.textForm?.comb?.border, ...patch } }) }
function borderColor(value: unknown) { if (typeof value === 'string') combBorder({ color: value }) }
function radioGroup(value: string) {
  if (!props.readOnly) emit('patch', { checkbox: { ...props.control.checkbox,
    checked: props.control.checked ?? props.control.checkbox?.checked ?? false, groupKey: value || undefined } })
}
</script>

<template>
  <FormItem :name="['form', 'required']">
    <Checkbox :checked="control.form?.required ?? false" :disabled="readOnly"
      @change="event => form({ required: event.target.checked })">必填表单项</Checkbox>
  </FormItem>
  <FormItem :name="['form', 'key']" label="表单键">
    <Input :value="control.form?.key" :disabled="readOnly" @update:value="value => form({ key: value })" />
  </FormItem>
  <FormItem :name="['form', 'helpText']" label="填写提示">
    <Input :value="control.form?.helpText" :disabled="readOnly" @update:value="value => form({ helpText: value })" />
  </FormItem>
  <FormItem :name="['form', 'label']" label="表单标签">
    <Input :value="control.form?.label" :disabled="readOnly" @update:value="value => form({ label: value })" />
  </FormItem>
  <FormItem v-if="control.type === DocControlType.Checkbox" :name="['checkbox', 'groupKey']" label="单选分组" extra="填写分组名称后，同组只能选中一项；留空作为普通复选框。">
    <Input :value="control.checkbox?.groupKey" :disabled="readOnly"
      @update:value="radioGroup" />
  </FormItem>
  <template v-if="control.type === DocControlType.Text">
    <FormItem :name="['textForm', 'maxCharacters']" label="最大字符数" extra="0 表示不限；掩码按自身长度限制。">
      <InputNumber :value="Math.max(0, control.textForm?.maxCharacters ?? 0)" :min="control.textForm?.comb ? 1 : 0" :max="control.textForm?.comb ? 1000 : 1000000" :precision="0"
        :disabled="readOnly || control.textForm?.format?.type === 'mask'" @change="value => textForm({ maxCharacters: Number(value ?? 0) })" />
    </FormItem>
    <FormItem :name="['textForm', 'format', 'type']" label="文本格式">
      <Select :value="control.textForm?.format?.type ?? 'none'" :options="formats" :disabled="readOnly" @change="formatType" />
    </FormItem>
    <FormItem v-if="control.textForm?.format?.type === 'mask' || control.textForm?.format?.type === 'regExp'"
      :name="['textForm', 'format', 'value']" :label="control.textForm.format.type === 'mask' ? '掩码' : '正则表达式'"
      :extra="control.textForm.format.type === 'mask' ? '9：数字；a/A：字母；O：数字或字母；X：任意字符；反斜杠转义。' : undefined">
      <Input :value="control.textForm.format.value" :disabled="readOnly" @update:value="value => format({ value })" />
    </FormItem>
    <FormItem :name="['textForm', 'format', 'symbols']" label="允许的字符" extra="留空表示不额外限制。">
      <Input :value="control.textForm?.format?.symbols" :disabled="readOnly" @update:value="value => format({ symbols: value })" />
    </FormItem>
    <FormItem :name="['textForm', 'comb']">
      <Checkbox :checked="!!control.textForm?.comb" :disabled="readOnly" @change="event => setComb(event.target.checked)">方格文本</Checkbox>
    </FormItem>
    <template v-if="control.textForm?.comb">
      <FormItem :name="['textForm', 'comb', 'widthRule']" label="格宽规则">
        <Select :value="control.textForm.comb.widthRule ?? 'auto'" :disabled="readOnly"
          :options="[{ value: 'auto', label: '自动' }, { value: 'atLeast', label: '至少' }, { value: 'exact', label: '固定' }]"
          @change="value => comb({ widthRule: value as DocumentTextFormComb['widthRule'] })" />
      </FormItem>
      <FormItem :name="['textForm', 'comb', 'widthTwips']" label="格宽">
        <Select :value="(control.textForm.comb.widthTwips ?? 0) < 0 ? 'percent' : 'pt'" :disabled="readOnly || control.textForm.comb.widthRule === 'auto'"
          :options="[{ value: 'pt', label: '磅' }, { value: 'percent', label: '字体高度百分比' }]"
          @change="value => comb({ widthTwips: value === 'percent' ? -100 : 240 })" />
        <InputNumber :value="(control.textForm.comb.widthTwips ?? 0) < 0 ? -(control.textForm.comb.widthTwips ?? 0) : (control.textForm.comb.widthTwips ?? 0) / 20"
          :disabled="readOnly || (control.textForm.comb.widthRule ?? 'auto') === 'auto'" :min="0" :max="(control.textForm.comb.widthTwips ?? 0) < 0 ? 31680 : 1584" :precision="2"
          @change="value => comb({ widthTwips: Math.round(Number(value ?? 0) * ((control.textForm?.comb?.widthTwips ?? 0) < 0 ? -1 : 20)) })" />
      </FormItem>
      <FormItem :name="['textForm', 'comb', 'placeholderSymbol']" label="空格占位符">
        <Input :value="control.textForm.comb.placeholderSymbol" :disabled="readOnly" @update:value="value => comb({ placeholderSymbol: value })" />
      </FormItem>
      <FormItem :name="['textForm', 'comb', 'placeholderFont']" label="占位符字体">
        <Input :value="control.textForm.comb.placeholderFont" :disabled="readOnly" @update:value="value => comb({ placeholderFont: value })" />
      </FormItem>
      <FormItem :name="['textForm', 'comb', 'border', 'style']" label="格线">
        <Select :value="control.textForm.comb.border?.style ?? 'none'" :disabled="readOnly"
          :options="[{ value: 'none', label: '无' }, { value: 'solid', label: '实线' }, { value: 'dashed', label: '虚线' }, { value: 'dotted', label: '点线' }, { value: 'double', label: '双线' }]"
          @change="value => combBorder({ style: value as NonNullable<DocumentTextFormComb['border']>['style'] })" />
      </FormItem>
      <FormItem :name="['textForm', 'comb', 'border', 'widthPt']" label="格线宽度（磅）">
        <InputNumber :value="control.textForm.comb.border?.widthPt ?? 0.5" :min="0" :max="12" :step="0.125" :disabled="readOnly"
          @change="value => combBorder({ widthPt: Number(value ?? 0.5) })" />
      </FormItem>
      <FormItem :name="['textForm', 'comb', 'border', 'color']" label="格线颜色">
        <ColorPicker :value="control.textForm.comb.border?.color === 'auto' ? undefined : control.textForm.comb.border?.color" value-format="hex" :disabled="readOnly" @update:value="borderColor" />
      </FormItem>
    </template>
  </template>
</template>
