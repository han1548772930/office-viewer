<script setup lang="ts">
import { Button, Dropdown, Tooltip } from 'antdv-next'
import { ChevronDown, ClipboardPaste } from 'lucide-vue-next'
import { computed, h, ref, type VNode } from 'vue'
import { DOCUMENT_PASTE_OPTIONS, type DocumentPasteMode } from '../../features/document/services/document-clipboard'
import type { OfficeTranslator } from '../../i18n/office-i18n'
import '../../platform/ribbon/office-menu-popup.css'

const props = defineProps<{ mode: DocumentPasteMode; position: { x: number; y: number }; busy?: boolean; translate?: OfficeTranslator }>()
const emit = defineEmits<{ change: [mode: DocumentPasteMode]; dismiss: [] }>()
const open = ref(false)
const title = computed(() => props.translate?.('doc.paste.options', '粘贴选项') ?? '粘贴选项')
const items = computed(() => DOCUMENT_PASTE_OPTIONS.map(({ value, label }) => ({ key: value,
  label: props.translate?.(`doc.context.paste-special.${value}`, label) ?? label, disabled: props.busy })))

function choose(key: unknown): void {
  const option = DOCUMENT_PASTE_OPTIONS.find(item => item.value === key)
  if (option && !props.busy) emit('change', option.value)
}

function dismissOnEscape(event: KeyboardEvent): void {
  if (event.key !== 'Escape' || event.isComposing || event.keyCode === 229) return
  event.preventDefault()
  event.stopPropagation()
  open.value = false
  emit('dismiss')
}

function renderMenu(menu: VNode): VNode {
  return h('div', { onKeydownCapture: dismissOnEscape }, [menu])
}
</script>

<template>
  <div class="document-paste-options" :style="{ '--paste-anchor-x': position.x + 'px', top: position.y + 'px' }" @keydown.capture="dismissOnEscape">
    <Dropdown v-model:open="open" placement="bottomLeft" :trigger="['click']" auto-focus :destroy-on-hidden="true"
      :popup-render="renderMenu" :menu="{
      rootClass: 'office-command-menu',
      items,
      selectable: true, selectedKeys: [mode], onClick: info => choose(info.key),
    }">
      <Tooltip :title="title"><Button class="document-paste-options__trigger" size="small" :aria-label="title" :aria-busy="busy"
        aria-haspopup="menu" :aria-expanded="open" @mousedown.prevent>
        <ClipboardPaste :size="14" aria-hidden="true" /><ChevronDown :size="10" aria-hidden="true" />
      </Button></Tooltip>
    </Dropdown>
  </div>
</template>

<style scoped>
.document-paste-options {
  --paste-trigger-width: 44px;
  position: absolute;
  z-index: 5;
  left: min(var(--paste-anchor-x), max(0px, 100% - var(--paste-trigger-width)));
}
.document-paste-options__trigger { width: var(--paste-trigger-width); gap: 3px; padding-inline: 4px; }
</style>
