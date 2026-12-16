<script setup lang="ts">
import { Alert, Button, Checkbox, Form, FormItem, InputNumber, Modal, Select, SpaceCompact } from 'antdv-next'
import { computed, onUnmounted, ref, shallowRef, useId, watch } from 'vue'
import { ExternalLink, PanelsTopLeft, Plus, Trash2 } from 'lucide-vue-next'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { NATIVE_WORKBOOK_WINDOW_LIMIT, type NativeWorkbookWindow } from '../../domain/workbook-views.ts'
import { canEditWorksheetProtection, canViewWorksheetProtection } from '../../features/sheet-protection/range-protection.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { workbookWindows } from '../../features/sheet-protection/workbook-window-settings.ts'
import { captureSheetProtectionUiHost, type SheetProtectionStandaloneContext, type SheetProtectionUiHost } from './sheet-protection-ui-host.ts'

const selectorId = useId()
const props = defineProps<{ open: boolean; studio?: OfficeStudio; unitId: string; sheetId: string;
  active: boolean; standalone?: SheetProtectionStandaloneContext; canOpenWindow?: boolean }>()
const emit = defineEmits<{ 'update:open': [value: boolean]; applied: []; closed: []; view: [index: number] }>()
const host = shallowRef<SheetProtectionUiHost>(), windows = ref<NativeWorkbookWindow[]>([])
const selected = ref(0), error = ref('')
const generation = ref(0)
const original = shallowRef<NativeWorkbookWindow[]>([])
const dirty = computed(() => !equivalentModelData(original.value, windows.value))
const currentHost = computed(() => { generation.value; return !!host.value?.current() })
const current = computed(() => windows.value[selected.value])
const locked = computed(() => host.value?.model.nativeProtection?.flags.windows === true)
const editable = computed(() => currentHost.value && !!host.value && !locked.value && !props.studio?.isReadOnly
  && canEditWorksheetProtection(host.value.sheet, host.value.userId))
const sheetOptions = computed(() => host.value?.model.sheets.filter(sheet => sheet.visible !== false
  && ![1, 2, 'hidden', 'veryHidden'].includes(sheet.metadata?.hiddenState as string | number))
  .map(sheet => ({ value: sheet.id, label: sheet.name })) ?? [])
const windowOptions = computed(() => windows.value.map((_, index) => ({ value: index, label: index === 0 ? '主窗口' : '窗口 ' + (index + 1) })))
const canViewWindow = computed(() => {
  if (!props.studio || !props.canOpenWindow || selected.value <= 0 || dirty.value || !currentHost.value) return false
  const saved = original.value[selected.value]
  return !!saved && (saved.visibility ?? 'visible') === 'visible'
})
const visibilityOptions = [{ value: 'visible', label: '可见' }, { value: 'hidden', label: '隐藏' }, { value: 'veryHidden', label: '深度隐藏' }]
const numberFields = [
  { name: 'xWindow', label: '水平位置（twip）', min: -2147483648, max: 2147483647 },
  { name: 'yWindow', label: '垂直位置（twip）', min: -2147483648, max: 2147483647 },
  { name: 'windowWidth', label: '窗口宽度（twip）', min: 0, max: 4294967295 },
  { name: 'windowHeight', label: '窗口高度（twip）', min: 0, max: 4294967295 },
  { name: 'tabRatio', label: '标签栏比例（千分数）', min: 0, max: 1000 },
] as const

watch(() => [props.open, props.studio, props.unitId, props.sheetId, props.active] as const, () => {
  host.value?.revoke(); host.value = undefined
  original.value = []; windows.value = []; selected.value = 0; error.value = ''
  if (!props.open || !props.active) return
  try {
    const target = captureSheetProtectionUiHost({ studio: () => props.studio, workbookId: () => props.unitId,
      sheetId: () => props.sheetId, active: () => props.active && props.open }, props.standalone)
    if (!target || target.model.sheets.some(sheet => !canViewWorksheetProtection(sheet, target.userId))) {
      throw new Error('当前用户没有查看工作簿窗口的权限。')
    }
    for (const sheet of target.model.sheets) target.studio?.assertCanViewWorksheet(target.unitId, sheet.id)
    original.value = workbookWindows(target.model)
    windows.value = workbookWindows(target.model)
    host.value = target
  } catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
}, { immediate: true })
function dismiss() {
  host.value?.revoke()
  host.value = undefined
  windows.value = []; original.value = []
  emit('update:open', false)
}
watch(() => props.studio, (studio, _previous, onCleanup) => {
  if (!studio) return
  const changed = studio.events.addEvent('CommandExecuted', () => {
    const target = host.value
    if (!target) return
    generation.value++
    if (!target.sameTarget()) dismiss()
    else if (!target.current()) error.value = '工作簿已变化，请关闭并重新打开窗口设置。'
  })
  const disposed = studio.events.addEvent('WorkbookDisposed', event => { if (event.workbookId === host.value?.unitId) dismiss() })
  const permission = studio.events.addEvent('ContentReadPermissionChanged', event => { if (event.unitId === host.value?.unitId) dismiss() })
  onCleanup(() => { changed.dispose(); disposed.dispose(); permission.dispose() })
}, { immediate: true })
onUnmounted(() => host.value?.revoke())

function viewSelected() {
  if (!canViewWindow.value || !host.value?.current()) return
  const saved = workbookWindows(host.value.model)
  if (equivalentModelData(saved, windows.value)) emit('view', selected.value)
}

function set<K extends keyof NativeWorkbookWindow>(key: K, value: NativeWorkbookWindow[K]): void {
  if (!editable.value || !current.value) return
  current.value[key] = value
  error.value = ''
}
function setNumber(key: typeof numberFields[number]['name'], value: unknown): void {
  if (typeof value === 'number' || value === null) set(key, value ?? undefined)
}
function newWindow(): void {
  if (!editable.value || windows.value.length >= NATIVE_WORKBOOK_WINDOW_LIMIT) return
  const activeSheetId = host.value?.model.activeSheetId
  windows.value.push({ activeSheetId, firstSheetId: sheetOptions.value[0]?.value, visibility: 'visible' })
  selected.value = windows.value.length - 1
}
function removeWindow(): void {
  if (!editable.value || selected.value <= 0) return
  windows.value.splice(selected.value, 1)
  selected.value = Math.min(selected.value, windows.value.length - 1)
}
function save(): void {
  if (!editable.value || !host.value) return
  try {
    const target = host.value
    target.assertCurrent()
    if (!dirty.value) { dismiss(); return }
    const changed = target.executeWindows(windows.value)
    if (host.value !== target) return
    if (!changed) {
      const current = target.getModel()
      if (!current || !equivalentModelData(workbookWindows(current), windows.value)) {
        error.value = '窗口设置没有应用，草稿已保留。'
        return
      }
    } else emit('applied')
    dismiss()
  } catch (reason) { error.value = reason instanceof Error ? reason.message : String(reason) }
}
</script>

<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="open" title="工作簿窗口" ok-text="应用" cancel-text="关闭" :width="560" :mask="{ closable: false }"
    :ok-button-props="{ disabled: !editable }" :focusable="{ focusTriggerAfterClose: false }" @ok="save"
    @cancel="emit('update:open', false)" >
    <Form v-if="current" layout="vertical" @finish="save">
      <FormItem label="选择工作簿窗口" :html-for="selectorId">
        <SpaceCompact block>
          <Select :id="selectorId" v-model:value="selected" :options="windowOptions" aria-label="选择工作簿窗口" />
          <Button title="新增窗口" aria-label="新增窗口" :disabled="!editable || windows.length >= NATIVE_WORKBOOK_WINDOW_LIMIT" @click="newWindow">
            <template #icon><Plus :size="16" /></template>
          </Button>
          <Button title="删除窗口" aria-label="删除窗口" :disabled="!editable || selected === 0" @click="removeWindow">
            <template #icon><Trash2 :size="16" /></template>
          </Button>
          <Button v-if="canViewWindow" title="打开次窗口" aria-label="打开次窗口" @click="viewSelected">
            <template #icon><ExternalLink :size="16" /></template>
          </Button>
        </SpaceCompact>
      </FormItem>
      <div class="workbook-window-fields">
        <FormItem label="活动工作表"><Select :value="current.activeSheetId" :options="sheetOptions" :disabled="!editable || selected === 0"
          aria-label="活动工作表" @update:value="value => { if (typeof value === 'string') set('activeSheetId', value) }" /></FormItem>
        <FormItem label="起始工作表标签"><Select :value="current.firstSheetId" :options="sheetOptions" :disabled="!editable"
          aria-label="起始工作表标签" @update:value="value => { if (typeof value === 'string') set('firstSheetId', value) }" /></FormItem>
        <FormItem v-for="field in numberFields" :key="field.name" :label="field.label">
          <InputNumber :value="current[field.name]" :min="field.min" :max="field.max" :precision="0" :disabled="!editable"
            :aria-label="field.label" @update:value="value => setNumber(field.name, value)" />
        </FormItem>
        <FormItem label="窗口可见性"><Select :value="current.visibility ?? 'visible'" :options="visibilityOptions" :disabled="!editable"
          aria-label="窗口可见性" @update:value="value => { if (value === 'visible' || value === 'hidden' || value === 'veryHidden') set('visibility', value) }" /></FormItem>
      </div>
      <FormItem label="窗口选项">
        <div class="workbook-window-fields">
          <Checkbox :checked="current.minimized ?? false" :disabled="!editable" @update:checked="value => set('minimized', value)">最小化</Checkbox>
          <Checkbox :checked="current.showSheetTabs ?? true" :disabled="!editable" @update:checked="value => set('showSheetTabs', value)">工作表标签</Checkbox>
          <Checkbox :checked="current.showHorizontalScroll ?? true" :disabled="!editable" @update:checked="value => set('showHorizontalScroll', value)">水平滚动条</Checkbox>
          <Checkbox :checked="current.showVerticalScroll ?? true" :disabled="!editable" @update:checked="value => set('showVerticalScroll', value)">垂直滚动条</Checkbox>
          <Checkbox :checked="current.autoFilterDateGrouping ?? true" :disabled="!editable" @update:checked="value => set('autoFilterDateGrouping', value)">筛选日期分组</Checkbox>
        </div>
      </FormItem>
    </Form>
    <Alert v-if="dirty && canOpenWindow && selected > 0 && !error" type="info" show-icon message="请先应用窗口设置，再打开次窗口。" />
    <Alert v-if="locked" type="info" show-icon message="工作簿窗口已保护">
      <template #icon><PanelsTopLeft :size="16" /></template>
    </Alert>
    <Alert v-if="error" type="error" show-icon :message="error" />
  </Modal>
</template>

<style scoped>
.workbook-window-fields { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); column-gap: 16px; }
.workbook-window-fields :deep(.ant-input-number) { width: 100%; }
@media (max-width: 480px) {
  .workbook-window-fields { grid-template-columns: 1fr; }
}
</style>
