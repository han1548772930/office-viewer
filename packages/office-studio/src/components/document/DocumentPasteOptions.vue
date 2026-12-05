<script setup lang="ts">
import { Button, Dropdown, Tooltip } from 'antdv-next'
import { ClipboardPaste } from 'lucide-vue-next'
import { DOCUMENT_PASTE_OPTIONS, type DocumentPasteMode } from '../../features/document/services/document-clipboard'
import '../../platform/ribbon/office-menu-popup.css'

const props = defineProps<{ mode: DocumentPasteMode; position: { x: number; y: number } }>()
const emit = defineEmits<{ change: [mode: DocumentPasteMode]; dismiss: [] }>()
function choose(key: unknown): void {
  const option = DOCUMENT_PASTE_OPTIONS.find(item => item.value === key)
  if (option && option.value !== props.mode) emit('change', option.value)
}
</script>

<template>
  <div class="document-paste-options" :style="{ left: position.x + 'px', top: position.y + 'px' }" @keydown.esc.stop="emit('dismiss')">
    <Dropdown placement="bottomLeft" :trigger="['click']" :menu="{
      rootClass: 'office-command-menu',
      items: DOCUMENT_PASTE_OPTIONS.map(({ value, label }) => ({ key: value, label })),
      selectable: true, selectedKeys: [mode], onClick: info => choose(info.key),
    }">
      <Tooltip title="粘贴选项"><Button size="small" aria-label="粘贴选项"><template #icon><ClipboardPaste :size="14" aria-hidden="true" /></template></Button></Tooltip>
    </Dropdown>
  </div>
</template>

<style scoped>
.document-paste-options { position: absolute; z-index: 5; }
</style>
