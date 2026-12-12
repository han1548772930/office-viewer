<script setup lang="ts">
import { Button, Divider, Tooltip, theme } from 'antdv-next'
import { AlignCenter, AlignEndVertical, AlignJustify, AlignLeft, AlignRight, AlignStartVertical, Bold, Italic,
  RotateCcw, Strikethrough, Underline, AlignCenterVertical } from 'lucide-vue-next'
import type { DocumentCommand } from '../../features/document/commands/document-commands'
import type { DocumentTableActionState } from '../../features/document/commands/table-commands'
import type { DocumentTableCommand } from '../../features/document/commands/table-command-types'
import type { DocumentTableCellRange } from '../../features/document/model/document-table-grid'
import type { RunPatch } from '../../features/document/model/document-model'

type Horizontal = Extract<DocumentTableCommand, { id: 'doc.command.table-set-text-align' }>['value']
type Vertical = Extract<DocumentTableCommand, { id: 'doc.command.table-set-vertical-align' }>['value']
const props = defineProps<{ id: string; tableId: string; range: DocumentTableCellRange; marks: RunPatch;
  align?: string; vertical: Vertical; textAvailable: boolean; clearAvailable: boolean;
  commandState: (command: DocumentTableCommand) => DocumentTableActionState; part?: 'text' | 'vertical' }>()
const emit = defineEmits<{ command: [command: DocumentCommand, close: boolean] }>()
const { token } = theme.useToken()
const text = [{ value: 'bold', label: '粗体', icon: Bold }, { value: 'italic', label: '斜体', icon: Italic },
  { value: 'underline', label: '下划线', icon: Underline }, { value: 'strike', label: '删除线', icon: Strikethrough }] as const
const horizontal = [{ value: 'left', label: '左对齐', icon: AlignLeft }, { value: 'center', label: '居中', icon: AlignCenter },
  { value: 'right', label: '右对齐', icon: AlignRight }, { value: 'justify', label: '两端对齐', icon: AlignJustify }] as const
const verticalOptions = [{ value: 'top', label: '顶端对齐', icon: AlignStartVertical },
  { value: 'center', label: '垂直居中', icon: AlignCenterVertical }, { value: 'bottom', label: '底端对齐', icon: AlignEndVertical }] as const
function horizontalCommand(value: Horizontal): DocumentTableCommand {
  return { id: 'doc.command.table-set-text-align', tableId: props.tableId, range: props.range, value }
}
function verticalCommand(value: Vertical): DocumentTableCommand {
  return { id: 'doc.command.table-set-vertical-align', tableId: props.tableId, range: props.range, value }
}
</script>

<template>
  <section :id="id" class="document-table-text-panel" role="group" :aria-label="part === 'vertical' ? '单元格垂直对齐' : '文字格式'"
    :style="{ '--table-text-active': token.controlItemBgActive }" @pointerdown.stop>
    <div v-if="part !== 'vertical'" class="document-table-text-panel-row">
      <Tooltip v-for="button in text" :key="button.value" :title="button.label" placement="bottom">
        <Button type="text" size="small" :aria-label="button.label" :aria-pressed="marks[button.value] === true" :disabled="!textAvailable"
          @click="emit('command', { id: 'doc.command.format-text', patch: { [button.value]: marks[button.value] !== true } }, false)">
          <component :is="button.icon" :size="16" />
        </Button>
      </Tooltip>
    </div>
    <slot v-if="part === 'text'" name="fonts" />
    <Divider v-if="!part" class="document-table-text-panel-divider" />
    <div v-if="part !== 'vertical'" class="document-table-text-panel-row">
      <Tooltip v-for="button in horizontal" :key="button.value" :title="button.label" placement="bottom">
        <Button type="text" size="small" :aria-label="button.label" :aria-pressed="(align ?? 'left') === button.value"
          :disabled="!commandState(horizontalCommand(button.value)).available" @click="emit('command', horizontalCommand(button.value), false)">
          <component :is="button.icon" :size="16" />
        </Button>
      </Tooltip>
    </div>
    <Divider v-if="!part" class="document-table-text-panel-divider" />
    <div class="document-table-text-panel-row">
      <Tooltip v-for="button in verticalOptions" :key="button.value" :title="button.label" placement="bottom">
        <Button type="text" size="small" :aria-label="button.label" :aria-pressed="vertical === button.value"
          :disabled="!commandState(verticalCommand(button.value)).available" @click="emit('command', verticalCommand(button.value), false)">
          <component :is="button.icon" :size="16" />
        </Button>
      </Tooltip>
      <Tooltip v-if="!part" title="清除格式">
        <Button type="text" size="small" aria-label="清除格式" :disabled="!clearAvailable" @click="emit('command', { id: 'doc.command.clear-formatting' }, true)">
          <RotateCcw :size="16" />
        </Button>
      </Tooltip>
    </div>
  </section>
</template>

<style scoped>
.document-table-text-panel { display: grid; gap: 6px; }
.document-table-text-panel-row { display: flex; align-items: center; gap: 4px; }
.document-table-text-panel :deep(.ant-btn[aria-pressed='true']) { background: var(--table-text-active); }
.document-table-text-panel-divider { margin: 2px 0; }
</style>
