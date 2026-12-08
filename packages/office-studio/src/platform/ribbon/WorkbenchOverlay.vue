<script setup lang="ts">
import { computed, onBeforeUnmount, ref } from 'vue'
import { Drawer, Modal } from 'antdv-next'
import type { WorkbenchMenuRegistry } from './workbench-menu-registry'
import type { OfficeOverlayEntry } from './workbench-ui-extensions'
const props = defineProps<{ registry: WorkbenchMenuRegistry; entry: OfficeOverlayEntry }>()
const composing = ref(false)
const scope = ref<HTMLElement>()
const focus = typeof document === 'undefined' ? null : document.activeElement
const component = computed(() => typeof props.entry.component === 'string' ? props.registry.getComponent(props.entry.component) : props.entry.component)
const open = computed(() => { void props.registry.version.value; return props.entry.open })
function close() { if (!composing.value) props.registry.ui.close(props.entry) }
function finished() {
  props.registry.ui.finish(props.entry)
  if (!(focus instanceof HTMLElement) || !focus.isConnected || !focus.getClientRects().length) return
  const current = focus.ownerDocument.activeElement
  if (current === focus.ownerDocument.body || current === focus || current && scope.value?.contains(current)) focus.focus({ preventScroll: true })
}
onBeforeUnmount(() => { if (!props.entry.open) finished() })
</script>
<template>
  <Modal v-if="entry.kind === 'dialog'" :open="open" :title="entry.title" :width="entry.width" :footer="null" destroy-on-hidden
    :keyboard="!composing" :closable="{ disabled: composing, afterClose: finished }" :mask-closable="!composing" :focus-trigger-after-close="false"
    :after-open-change="value => { if (value) registry.ui.opened(entry) }" @cancel="close">
    <div ref="scope" @compositionstart="composing = true" @compositionend="composing = false"><component :is="component" v-if="component" v-bind="entry.props" /></div>
  </Modal>
  <Drawer v-else :open="open" :title="entry.title" :size="entry.width ?? 378" destroy-on-hidden :keyboard="!composing" :closable="!composing" :mask-closable="!composing"
    :after-open-change="value => { if (value) registry.ui.opened(entry); else finished() }" @close="close">
    <div ref="scope" @compositionstart="composing = true" @compositionend="composing = false"><component :is="component" v-if="component" v-bind="entry.props" /></div>
  </Drawer>
</template>
