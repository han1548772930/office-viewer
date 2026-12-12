<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Alert, Button, Drawer, Empty, Form, FormItem, Input, Space, Tooltip, theme } from 'antdv-next'
import { ArrowDown, ArrowUp, ChevronDown, ChevronRight, Eye, EyeOff, Lock, Unlock } from 'lucide-vue-next'
import type { SheetDrawingRef, SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import type { SheetShapePatch } from '../../features/sheet-shapes/sheet-shape-authoring.ts'
import { sheetLayerShapeType, type SheetDrawingObjectEntry, type SheetDrawingPropertiesPatch } from '../../features/sheet-drawings/sheet-drawing-properties.ts'
import { layerKey, sheetLayerPanel, sheetLayerTextPatch, type SheetLayerFilter, type SheetLayerSection } from '../../features/sheet-drawings/sheet-layer-panel.ts'
import { useSheetMenuComposition } from './use-sheet-menu-composition.ts'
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
const nameInput = useSheetMenuComposition()
const descriptionInput = useSheetMenuComposition()
const labels = computed(() => sheetLayerLocales[props.locale ?? 'zh-CN'] ?? sheetLayerLocales['en-US']!)
const query = ref(''), filter = ref<SheetLayerFilter>('all')
const collapsed = ref(new Set<SheetLayerSection>())
const entries = computed<readonly SheetDrawingObjectEntry[]>(() => props.objects ?? [...props.shapes ?? []].reverse().map(shape =>
  ({ ...shape, shapeType: sheetLayerShapeType(shape), ref: { kind: 'shape' as const, id: shape.id }, depth: 0, available: true, label: '形状' })))
const panel = computed(() => sheetLayerPanel(entries.value, props.selected, query.value, filter.value, undefined, props.locale))
const current = computed(() => panel.value.current)
const currentName = computed(() => current.value && panel.value.names.get(layerKey(current.value.ref)) || '')
const modes = computed(() => [ ['all', labels.value.filterAll], ['hidden', labels.value.filterHidden], ['locked', labels.value.filterLocked] ] as const)
function toggle(id: SheetLayerSection) {
  if (collapsed.value.has(id)) collapsed.value.delete(id)
  else collapsed.value.add(id)
}
function select(entry: SheetDrawingObjectEntry, event: MouseEvent) {
  if (!entry.available || !props.open) return
  emit('select', entry.ref, event.ctrlKey || event.metaKey)
}
watch(() => props.open, open => {
  if (!open) { nameInput.reset(); descriptionInput.reset(); query.value = ''; filter.value = 'all'; collapsed.value.clear() }
})
function patch(entry: SheetDrawingObjectEntry, value: SheetDrawingPropertiesPatch) {
  if (props.disabled || !props.open || !entry.available) return
  if (props.objects) emit('object-patch', entry.ref, value)
  else if (entry.ref.kind === 'shape') {
    if (value.name === null) emit('patch', entry.ref.id, { clear: ['name'] })
    else if (value.description === null) emit('patch', entry.ref.id, { clear: ['description'] })
    else emit('patch', entry.ref.id, value as SheetShapePatch)
  }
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
const composing = new WeakSet<EventTarget>()
const resets = ref({ name: 0, description: 0 })
function composition(event: CompositionEvent) {
  if (!event.target) return
  if (event.type === 'compositionstart') composing.add(event.target)
  else composing.delete(event.target)
}
function focus(event: FocusEvent) {
  if (event.target && props.captureEdit) editOwners.set(event.target, props.captureEdit())
}
function commit(event: FocusEvent, field: 'name' | 'description') {
  const input = event.target as HTMLInputElement | HTMLTextAreaElement | null, entry = current.value
  if (!input || !entry || input.dataset.layerOwner !== layerKey(entry.ref) || input.dataset.original !== (entry[field] ?? '')) return
  const valid = editOwners.get(input)
  editOwners.delete(input)
  if (composing.delete(input) || props.disabled || !props.open || !entry.available || props.captureEdit && !valid?.()) {
    resets.value[field]++
    return
  }
  const change = sheetLayerTextPatch(entry, field, input.value, currentName.value)
  if (change) patch(entry, change)
  if (input.value !== (field === 'name' ? currentName.value : entry.description ?? '')) resets.value[field]++
}
function discard(event: KeyboardEvent) {
  if (event.key !== 'Escape' || event.defaultPrevented || !event.target) return
  const node = event.target as HTMLInputElement | HTMLTextAreaElement
  const field = node.tagName === 'TEXTAREA' ? 'description' : 'name'
  if (!node.dataset.layerOwner || composing.has(node) || (field === 'name' ? nameInput : descriptionInput).blocked(event)) return
  event.stopPropagation(); event.preventDefault()
  editOwners.delete(node)
  // Discard before blur. Remount the input with the current model, including fallback names.
  node.removeAttribute('data-layer-owner')
  node.blur()
  resets.value[field]++
}
function enter(event: KeyboardEvent) {
  if (nameInput.blocked(event) || event.target && composing.has(event.target)) return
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
            <div v-for="entry in section.rows" :key="layerKey(entry.ref)" class="layer-row"
              :class="{ 'layer-selected': panel.keys.has(layerKey(entry.ref)), 'layer-disabled': !entry.available }"
              :style="{ paddingInlineStart: `${entry.depth * 14 + 4}px` }" @click.self="select(entry, $event)">
              <Button class="layer-label" type="text" :title="panel.names.get(layerKey(entry.ref))" :aria-pressed="panel.keys.has(layerKey(entry.ref))"
                :disabled="!entry.available" @click="event => select(entry, event)">{{ panel.names.get(layerKey(entry.ref)) }}</Button>
              <Tooltip :title="entry.selectable === false ? labels.unlockHint : labels.lockHint">
                <Button type="text" :aria-pressed="entry.selectable === false" :aria-label="entry.selectable === false ? labels.unlock : labels.lock" :disabled="disabled || !entry.available" @click="patch(entry, { selectable: entry.selectable === false })">
                  <component :is="entry.selectable === false ? Lock : Unlock" :size="16" />
                </Button>
              </Tooltip>
              <Tooltip :title="entry.visible === false ? labels.show : labels.hide">
                <Button type="text" :aria-pressed="entry.visible === false" :aria-label="entry.visible === false ? labels.show : labels.hide" :disabled="disabled || !entry.available" @click="patch(entry, { visible: entry.visible === false })">
                  <component :is="entry.visible === false ? EyeOff : Eye" :size="16" />
                </Button>
              </Tooltip>
            </div>
          </template>
        </section>
      </div>
      <section v-if="current" :key="layerKey(current.ref)" class="layer-details" @keydown.capture="discard" @compositionstart="composition" @compositionend="composition" :style="{ borderColor: token.colorBorderSecondary }">
        <strong>{{ labels.details }}</strong>
        <FormItem :label="labels.name">
          <Input :key="`${resets.name}:${currentName}`" :default-value="currentName" :aria-label="labels.nameInput" :data-layer-owner="layerKey(current.ref)" :data-original="current.name ?? ''"
            :disabled="disabled || !current.available" @focus="focus" @blur="event => commit(event, 'name')" @compositionstart="nameInput.start" @compositionend="nameInput.end" @keydown.enter="enter" />
        </FormItem>
        <FormItem :label="labels.description">
          <Input.TextArea :key="`${resets.description}:${current.description ?? ''}`" :default-value="current.description ?? ''" :rows="3" @compositionstart="descriptionInput.start" @compositionend="descriptionInput.end" :aria-label="labels.description" :placeholder="labels.descriptionPlaceholder"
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
.layer-row { display: grid; grid-template-columns: minmax(0, 1fr) 28px 28px; align-items: center; gap: 4px; cursor: pointer; border-radius: 4px; }
.layer-row.layer-disabled { cursor: not-allowed; }
.layer-row:not(.layer-disabled):hover { background: v-bind('token.colorFillTertiary'); }
.layer-row.layer-selected, .layer-row.layer-selected:hover { background: v-bind('token.colorPrimaryBg'); }
.layer-row.layer-selected :deep(.layer-label), .layer-row :deep(.ant-btn:not(.layer-label)[aria-pressed="true"]) { color: v-bind('token.colorPrimaryText'); }
.layer-row :deep(.ant-btn:not(.layer-label)) { padding: 0; width: 28px; height: 28px; }
.layer-label { justify-content: flex-start; overflow: hidden; }
.layer-label :deep(span) { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.layer-details { display: grid; gap: 8px; border-top: 1px solid; padding-top: 12px; }
</style>
