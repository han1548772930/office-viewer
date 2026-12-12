<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Alert, Button, Form, FormItem, Input, Popconfirm, Select } from 'antdv-next'
import { Pencil, Plus, Trash2, X } from 'lucide-vue-next'
import { useRibbonTheme } from '../../platform/ribbon/ribbon-theme.ts'
import { SHEET_NAME_WORKBOOK_SCOPE, type SheetDefinedName, type SheetNameAction } from '../../features/sheet-workbench/sheet-defined-names.ts'

const props = defineProps<{
  owner: string; unitId: string; session: string; disabled: boolean; reference: string
  sheets: { id: string; name: string }[]; entries: SheetDefinedName[]
  submit: (action: SheetNameAction, entry: SheetDefinedName, session: string) => void
}>()
const emit = defineEmits<{ close: []; locate: [entry: SheetDefinedName] }>()
const themeStyle = useRibbonTheme()
const draft = ref<SheetDefinedName>(), creating = ref(false), error = ref(''), composing = ref(false)
const scopes = computed(() => [{ value: SHEET_NAME_WORKBOOK_SCOPE, label: '工作簿' }, ...props.sheets.map(sheet => ({ label: sheet.name, value: sheet.id }))])
function start(entry?: SheetDefinedName) {
  error.value = ''
  creating.value = !entry
  draft.value = entry ? { ...entry } : { id: crypto.randomUUID(), unitId: props.unitId, name: '', localSheetId: SHEET_NAME_WORKBOOK_SCOPE, formulaOrRefString: props.reference }
}
function cancel() { draft.value = undefined; error.value = ''; composing.value = false }
watch(() => props.session, cancel, { flush: 'sync' })
function save(action: SheetNameAction, entry: SheetDefinedName) {
  if (props.disabled || composing.value) return
  try { props.submit(action, { ...entry }, props.session); cancel() }
  catch (reason) { error.value = reason instanceof Error ? reason.message : '未能修改定义名称。' }
}
function keydown(event: KeyboardEvent) {
  if (event.key !== 'Escape' || event.isComposing || event.keyCode === 229 || composing.value || event.defaultPrevented) return
  event.preventDefault()
  if (draft.value) cancel()
  else emit('close')
}
</script>

<template>
  <aside class="sheet-defined-names" aria-label="管理名称" :style="themeStyle" :data-ribbon-editor-owner="owner" @keydown.stop="keydown"
    @compositionstart.capture="composing = true" @compositionend.capture="composing = false">
    <header><h2>管理名称</h2><Button type="text" aria-label="关闭名称管理" @click="emit('close')"><X :size="16" /></Button></header>
    <Alert v-if="error" type="error" :message="error" />
    <Form v-if="draft" layout="vertical" :model="draft" @finish="draft && save(creating ? 'insert' : 'set', draft)">
      <FormItem label="名称" name="name" required><Input v-model:value="draft.name" aria-label="名称" :maxlength="255" /></FormItem>
      <FormItem label="作用域" name="localSheetId"><Select v-model:value="draft.localSheetId" aria-label="作用域" :options="scopes" /></FormItem>
      <FormItem label="引用位置或公式" name="formulaOrRefString" required><Input v-model:value="draft.formulaOrRefString" aria-label="引用位置或公式" /></FormItem>
      <FormItem label="备注" name="comment"><Input.TextArea v-model:value="draft.comment" aria-label="备注" /></FormItem>
      <footer><Button @click="cancel">取消</Button><Button type="primary" html-type="submit" :disabled="disabled || composing">确定</Button></footer>
    </Form>
    <template v-else>
      <Button block :disabled="disabled" @click="start()"><Plus :size="14" />新建名称</Button>
      <div class="entries">
        <div v-for="item in entries" :key="item.id" class="entry">
          <Button type="text" class="entry-name" :title="item.comment || item.formulaOrRefString" @click="emit('locate', item)">{{ item.name }}</Button>
          <Button type="text" :aria-label="`编辑 ${item.name}`" :disabled="disabled" @click="start(item)"><Pencil :size="14" /></Button>
          <Popconfirm title="删除此定义名称？" ok-text="删除" cancel-text="取消" :disabled="disabled" @confirm="save('remove', item)">
            <Button type="text" :aria-label="`删除 ${item.name}`" :disabled="disabled"><Trash2 :size="14" /></Button>
          </Popconfirm>
          <small>{{ scopes.find(scope => scope.value === item.localSheetId)?.label }} · {{ item.formulaOrRefString }}</small>
        </div>
      </div>
    </template>
  </aside>
</template>

<style scoped>
.sheet-defined-names { display:flex; flex:1; flex-direction:column; gap:12px; padding:12px; min-width:0; min-height:0; overflow:auto; border-inline-start:1px solid var(--ribbon-border); color:var(--ribbon-text); background:var(--ribbon-background); }
header, footer { display:flex; gap:8px; align-items:center; justify-content:space-between; }
footer { justify-content:flex-end; }
h2 { margin:0; font-size:16px; font-weight:500; }
.entry { display:grid; grid-template-columns:minmax(0,1fr) auto auto; padding-block:8px; border-block-end:1px solid var(--ribbon-border); }
.entry-name { justify-content:flex-start; padding-inline:0; overflow:hidden; }
small { grid-column:1 / -1; overflow-wrap:anywhere; }
</style>
