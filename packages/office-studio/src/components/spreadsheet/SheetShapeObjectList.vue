<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Alert, Button, Drawer, Empty, Form, FormItem, Input, Space, Tooltip, theme } from 'antdv-next'
import { ArrowDown, ArrowUp, ChevronDown, ChevronRight, Eye, EyeOff, Lock, Unlock } from 'lucide-vue-next'
import type { SheetDrawingRef, SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import type { SheetShapePatch } from '../../features/sheet-shapes/sheet-shape-authoring.ts'
import type { SheetDrawingObjectEntry, SheetDrawingPropertiesPatch } from '../../features/sheet-drawings/sheet-drawing-properties.ts'
import { layerKey, sheetLayerPanel, type SheetLayerFilter, type SheetLayerSection } from '../../features/sheet-drawings/sheet-layer-panel.ts'
import { sheetLayerLocales } from '../../i18n/sheets/locales/layers.ts'

const props = defineProps<{ open: boolean; captureEdit?: () => () => boolean; locale?: string; shapes?: readonly SheetDrawingShapeDTO[]; objects?: readonly SheetDrawingObjectEntry[];
  selected: readonly SheetDrawingRef[]; disabled?: boolean; error?: string }>()
const emit = defineEmits<{
  close: []; closed: []; select: [ref: SheetDrawingRef, additive: boolean]; patch: [id: string, patch: SheetShapePatch]
  'object-patch': [ref: SheetDrawingRef, patch: SheetDrawingPropertiesPatch]
  'objects-patch': [refs: SheetDrawingRef[], patch: SheetDrawingPropertiesPatch]
  arrange: [id: string, type: 'forward' | 'backward']; 'object-arrange': [ref: SheetDrawingRef, type: 'forward' | 'backward']
}>()
const { token } = theme.useToken()
const labels = computed(() => sheetLayerLocales[props.locale ?? 'zh-CN'] ?? sheetLayerLocales['en-US']!)
const query = ref(''), filter = ref<SheetLayerFilter>('all'), focused = ref<string>()
const collapsed = ref(new Set<SheetLayerSection>())
const entries = computed<readonly SheetDrawingObjectEntry[]>(() => props.objects ?? [...props.shapes ?? []].reverse().map(shape =>
  ({ ...shape, ref: { kind: 'shape' as const, id: shape.id }, depth: 0, available: true, label: '形状' })))
const panel = computed(() => sheetLayerPanel(entries.value, props.selected, query.value, filter.value, focused.value))
const current = computed(() => panel.value.current)
const modes = computed(() => [ ['all', labels.value.filterAll], ['hidden', labels.value.filterHidden], ['locked', labels.value.filterLocked] ] as const)
function toggle(id: SheetLayerSection) {
  if (collapsed.value.has(id)) collapsed.value.delete(id)
  else collapsed.value.add(id)
}
function select(entry: SheetDrawingObjectEntry, event: MouseEvent) {
  if (!entry.available || !props.open) return
  focused.value = layerKey(entry.ref)
  emit('select', entry.ref, event.ctrlKey || event.metaKey)
}
watch(() => props.selected.map(layerKey), selected => {
  if (focused.value && !selected.includes(focused.value)) focused.value = undefined
})
watch(() => props.open, open => {
  if (!open) { query.value = ''; focused.value = undefined; filter.value = 'all'; collapsed.value.clear() }
})
function patch(entry: SheetDrawingObjectEntry, value: SheetDrawingPropertiesPatch) {
  if (props.disabled || !props.open || !entry.available) return
  if (props.objects) emit('object-patch', entry.ref, value)
  else if (entry.ref.kind === 'shape') emit('patch', entry.ref.id, value as SheetShapePatch)
}
function batch(field: 'visible' | 'selectable', value: boolean) {
  if (!props.open || props.disabled || !props.objects) return
  const refs = panel.value.enabled.filter(entry => (entry[field] !== false) !== value).map(entry => entry.ref)
  if (refs.length) emit('objects-patch', refs, { [field]: value })
}
function arrange(direction: 'forward' | 'backward') {
  const entry = current.value
  if (!entry || props.disabled || !props.open || !panel.value[direction]) return
  if (props.objects) emit('object-arrange', entry.ref, direction)
  else emit('arrange', entry.ref.id, direction)
}
const editOwners = new WeakMap<EventTarget, () => boolean>()
function focus(event: FocusEvent) {
  if (event.target && props.captureEdit) editOwners.set(event.target, props.captureEdit())
}
function commit(event: FocusEvent, field: 'name' | 'description') {
  const input = event.target as HTMLInputElement | HTMLTextAreaElement | null, entry = current.value
  if (!input || !entry || input.dataset.layerOwner !== layerKey(entry.ref) || input.dataset.original !== (entry[field] ?? '')) return
  const valid = editOwners.get(input)
  editOwners.delete(input)
  if (props.captureEdit && !valid?.()) { input.value = entry[field] ?? ''; return }
  const value = input.value.trim()
  if (value !== (entry[field] ?? '')) patch(entry, { [field]: value })
}
function enter(event: KeyboardEvent) {
  if (event.isComposing || event.keyCode === 229) return
  event.preventDefault(); (event.target as HTMLElement)?.blur()
}
</script>
<template>
  <Drawer :open="open" :title="labels.title" :size="360" :mask="false" :after-open-change="(shown: boolean) => { if (!shown) emit('closed') }" @close="emit('close')">
    <Form class="sheet-layers" layout="vertical" @submit.prevent @keydown.stop>
      <Alert v-if="error" type="error" :title="error" show-icon />
      <Space wrap>
        <template v-if="objects">
          <Button size="small" :disabled="disabled || !panel.enabled.length" @click="batch('visible', !panel.allVisible)">{{ panel.allVisible ? labels.hideAll : labels.showAll }}</Button>
          <Button size="small" :disabled="disabled || !panel.enabled.length" @click="batch('selectable', panel.allLocked)">{{ panel.allLocked ? labels.unlockAll : labels.lockAll }}</Button>
        </template>
        <template v-if="panel.arrange">
          <Tooltip :title="labels.moveForward"><Button size="small" :aria-label="labels.moveForward" :disabled="disabled || !panel.forward" @click="arrange('forward')"><ArrowUp :size="16" /></Button></Tooltip>
          <Tooltip :title="labels.moveBackward"><Button size="small" :aria-label="labels.moveBackward" :disabled="disabled || !panel.backward" @click="arrange('backward')"><ArrowDown :size="16" /></Button></Tooltip>
        </template>
      </Space>
      <FormItem><Input v-model:value="query" allow-clear :placeholder="labels.search" :aria-label="labels.search" /></FormItem>
      <Space><Button v-for="[mode, label] in modes" :key="mode" :aria-pressed="filter === mode" :type="mode === filter ? 'primary' : 'text'" size="small" @click="filter = mode">{{ label }}</Button></Space>
      <div class="layer-rows">
        <Empty v-if="!panel.sections.length" :description="labels.empty" />
        <section v-for="section in panel.sections" :key="section.id">
          <Button v-if="panel.showHeaders" type="text" block class="layer-label" :aria-expanded="!collapsed.has(section.id)" @click="toggle(section.id)">
            <component :is="collapsed.has(section.id) ? ChevronRight : ChevronDown" :size="14" />{{ section.id === 'floating' ? labels.sectionFloating : labels.sectionCanvas }}
          </Button>
          <template v-if="!panel.showHeaders || !collapsed.has(section.id)">
            <div v-for="entry in section.rows" :key="layerKey(entry.ref)" class="layer-row" :style="{ paddingInlineStart: `${entry.depth * 14}px` }">
              <Button class="layer-label" :type="panel.keys.has(layerKey(entry.ref)) ? 'primary' : 'text'" :aria-pressed="panel.keys.has(layerKey(entry.ref))"
                :disabled="!entry.available" @click="event => select(entry, event)">{{ entry.name || `${entry.label} · ${entry.ref.id}` }}</Button>
              <Tooltip :title="entry.selectable === false ? labels.unlockHint : labels.lockHint">
                <Button type="text" :aria-label="entry.selectable === false ? labels.unlock : labels.lock" :disabled="disabled || !entry.available" @click="patch(entry, { selectable: entry.selectable === false })">
                  <component :is="entry.selectable === false ? Lock : Unlock" :size="16" />
                </Button>
              </Tooltip>
              <Tooltip :title="entry.visible === false ? labels.show : labels.hide">
                <Button type="text" :aria-label="entry.visible === false ? labels.show : labels.hide" :disabled="disabled || !entry.available" @click="patch(entry, { visible: entry.visible === false })">
                  <component :is="entry.visible === false ? EyeOff : Eye" :size="16" />
                </Button>
              </Tooltip>
            </div>
          </template>
        </section>
      </div>
      <section v-if="current" :key="layerKey(current.ref)" class="layer-details" :style="{ borderColor: token.colorBorderSecondary }">
        <strong>{{ labels.details }}</strong>
        <FormItem :label="labels.name">
          <Input :key="current.name" :default-value="current.name ?? ''" :aria-label="labels.nameInput" :data-layer-owner="layerKey(current.ref)" :data-original="current.name ?? ''"
            :disabled="disabled || !current.available" @focus="focus" @blur="event => commit(event, 'name')" @keydown.enter="enter" />
        </FormItem>
        <FormItem :label="labels.description">
          <Input.TextArea :key="current.description" :default-value="current.description ?? ''" :rows="3" :aria-label="labels.description" :placeholder="labels.descriptionPlaceholder"
            :data-layer-owner="layerKey(current.ref)" :data-original="current.description ?? ''" :disabled="disabled || !current.available" @focus="focus" @blur="event => commit(event, 'description')" />
        </FormItem>
      </section>
      <p v-else>{{ labels.noSelection }}</p>
    </Form>
  </Drawer>
</template>
<style scoped>
.sheet-layers { display: flex; height: 100%; min-height: 0; flex-direction: column; gap: 8px; }
.sheet-layers :deep(.ant-form-item) { margin: 0; }
.layer-rows { flex: 1 1 auto; overflow-y: auto; min-height: 64px; }
.layer-row { display: grid; grid-template-columns: minmax(0, 1fr) 28px 28px; align-items: center; gap: 4px; }
.layer-row :deep(.ant-btn:not(.layer-label)) { padding: 0; width: 28px; height: 28px; }
.layer-label { justify-content: flex-start; overflow: hidden; }
.layer-label :deep(span) { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.layer-details { display: grid; gap: 8px; border-top: 1px solid; padding-top: 12px; }
</style>
