<script setup lang="ts">
import { computed, inject, ref } from 'vue'
import { Button, Form, FormItem, Input, Menu, Select } from 'antdv-next'
import { X } from 'lucide-vue-next'
import { SHEET_FUNCTION_CATALOG } from '../../features/sheet-workbench/sheet-function-catalog.ts'
import { OfficeTranslatorKey } from '../../i18n/office-i18n.ts'
import { SHEET_FUNCTION_CATEGORY_KEYS } from '../../i18n/sheet-function-category-labels.ts'
import { useRibbonTheme } from '../../platform/ribbon/ribbon-theme.ts'

defineProps<{ owner: string; disabled?: boolean }>()
const emit = defineEmits<{ close: []; insert: [name: string] }>()
const t = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const themeStyle = useRibbonTheme()
const text = ref(''), category = ref(''), name = ref(''), composing = ref(false)
const categories = [...new Set(SHEET_FUNCTION_CATALOG.map(entry => entry.category))]
const title = computed(() => t('function-catalog.title', '函数'))
const categoryOptions = computed(() => [{ value: '', label: t('function-catalog.all', '全部函数') },
  ...categories.map(value => ({ value, label: t(`function-categories.${SHEET_FUNCTION_CATEGORY_KEYS[value]}`, value) }))])
const entries = computed(() => SHEET_FUNCTION_CATALOG.filter(entry => (!category.value || entry.category === category.value)
  && entry.name.includes(text.value.trim().toUpperCase())))
const selected = computed(() => entries.value.find(entry => entry.name === name.value) ?? entries.value[0])
const items = computed(() => entries.value.map(entry => ({ key: entry.name, label: entry.name })))

function handleSearchKey(event: KeyboardEvent): void {
  if (composing.value || event.isComposing || event.keyCode === 229 || !selected.value) return
  const step = event.key === 'ArrowDown' ? 1 : event.key === 'ArrowUp' ? -1 : 0
  if (!step) return
  event.preventDefault()
  const index = entries.value.indexOf(selected.value), next = (index + step + entries.value.length) % entries.value.length
  name.value = entries.value[next]!.name
}
function handlePanelKey(event: KeyboardEvent): void {
  if (event.defaultPrevented || composing.value || event.isComposing || event.keyCode === 229 || event.key !== 'Escape') return
  event.preventDefault()
  emit('close')
}
</script>

<template>
  <aside class="sheet-function-catalog" :aria-label="title" :style="themeStyle" :data-ribbon-editor-owner="owner" @keydown.stop="handlePanelKey"
    @compositionstart.capture="composing = true" @compositionend.capture="composing = false">
    <header>
      <h2>{{ title }}</h2>
      <Button type="text" size="small" :aria-label="t('common.close', '关闭')" :disabled="composing" @click="emit('close')"><X :size="16" /></Button>
    </header>
    <Form layout="vertical" class="sheet-function-catalog-body" @submit.prevent>
      <FormItem no-style>
        <Input v-model:value="text" :auto-focus="true" :placeholder="t('function-catalog.search', '搜索函数')" :aria-label="t('function-catalog.search', '搜索函数')"
          @update:value="name = ''" @keydown="handleSearchKey" />
      </FormItem>
      <FormItem no-style>
        <Select v-model:value="category" :options="categoryOptions" :aria-label="t('function-catalog.all', '全部函数')" @update:value="name = ''" />
      </FormItem>
      <div class="sheet-function-catalog-results">
        <Menu mode="inline" :items="items" :selected-keys="selected ? [selected.name] : []" @click="item => { if (!composing) name = String(item.key) }" />
      </div>
      <div v-if="selected" class="sheet-function-catalog-detail">
        <strong>{{ selected.name }}</strong>
        <p>{{ selected.description }}</p>
        <p>{{ t('function-catalog.syntax', '语法') }} <code>{{ selected.name }}({{ selected.parameters.map(parameter => parameter.name).join(', ') }})</code></p>
      </div>
    </Form>
    <footer>
      <Button type="primary" :disabled="disabled || composing || !selected" @click="selected && emit('insert', selected.name)">
        {{ t('function-catalog.confirm', '应用') }}
      </Button>
    </footer>
  </aside>
</template>

<style scoped>
.sheet-function-catalog { display: flex; flex: 1; flex-direction: column; min-width: 0; min-height: 0; border-inline-start: 1px solid var(--ribbon-border); color: var(--ribbon-text); background: var(--ribbon-background); }
.sheet-function-catalog header, .sheet-function-catalog footer { display: flex; align-items: center; justify-content: space-between; padding: 12px; }
.sheet-function-catalog header h2 { margin: 0; font-size: 16px; font-weight: 500; }
.sheet-function-catalog footer { justify-content: flex-end; border-block-start: 1px solid var(--ribbon-border); }
.sheet-function-catalog-body { display: grid; align-content: start; flex: 1; min-height: 0; gap: 8px; padding: 0 12px 12px; overflow: auto; }
.sheet-function-catalog-results { min-height: 0; max-height: 240px; overflow: auto; border: 1px solid var(--ribbon-border); border-radius: 4px; }
.sheet-function-catalog-results :deep(.ant-menu) { border: 0; }
.sheet-function-catalog-detail { min-width: 0; overflow-wrap: anywhere; }
.sheet-function-catalog-detail p { margin: 4px 0; }
</style>
