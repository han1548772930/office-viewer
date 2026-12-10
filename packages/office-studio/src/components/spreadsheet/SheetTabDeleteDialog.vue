<script setup lang="ts">
import { Modal } from 'antdv-next'
import { inject } from 'vue'
import type { SheetTabActionRequest } from '../../features/sheet-workbench/use-sheet-tab-actions.ts'
import { OfficeTranslatorKey } from '../../i18n/office-i18n.ts'

const props = defineProps<{ request: SheetTabActionRequest; current: (request: SheetTabActionRequest) => boolean }>()
const emit = defineEmits<{ confirm: [requestId: number]; cancel: [requestId: number] }>()
const translate = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
</script>

<template>
  <Modal :open="true" :title="translate('sheet.footer.delete-sheet', '删除工作表')" :ok-text="translate('sheet.color.confirm', '确定')" :cancel-text="translate('sheet.color.cancel', '取消')" :width="360" :focusable="{ focusTriggerAfterClose: false }"
    :ok-button-props="{ danger: true, disabled: !current(request) }" @ok="emit('confirm', request.requestId)" @cancel="emit('cancel', request.requestId)">
    <p>{{ translate('sheet.footer.delete-confirm', '确认删除此工作表？') }}</p>
  </Modal>
</template>
