<script setup lang="ts">
import { Alert, Form, FormItem, Input, Modal } from 'antdv-next'
import { inject, ref, watch } from 'vue'
import type { SheetPivotTableSourcePickRequest } from './use-sheet-pivot-table-source-pick.ts'
import { OfficeTranslatorKey } from '../../i18n/office-i18n.ts'

const props = defineProps<{ request: SheetPivotTableSourcePickRequest; error: string }>()
const emit = defineEmits<{ change: [id: number, reference: string]; confirm: [id: number]; cancel: [] }>()
const t = inject(OfficeTranslatorKey, (_key: string, fallback: string) => fallback)
const composing = ref(false), reference = ref(props.request.reference)
watch(() => props.request.reference, value => { if (!composing.value) reference.value = value })
function change() { if (!composing.value && props.request.current()) emit('change', props.request.id, reference.value) }
function confirm() { change(); if (!composing.value) emit('confirm', props.request.id) }
</script>

<template>
  <Modal :open="true" :width="400" :mask="false" :scroll-lock="false" :keyboard="false"
    :focusable="{ trap: false, focusTriggerAfterClose: false }" :closable="!composing"
    :title="t('sheets-pivot-ui.sourceRangeLabel', '数据源')" :ok-text="t('sheets-pivot-ui.dialog.ok', '确定')"
    :cancel-text="t('sheets-pivot-ui.dialog.cancel', '取消')" @ok="confirm" @cancel="() => { if (!composing) emit('cancel') }">
    <Form layout="vertical" @submit.prevent @compositionstart.capture="composing = true" @compositionend.capture="composing = false; change()">
      <FormItem :label="t('sheets-pivot-ui.sourceRangeLabel', '数据源')">
        <Input v-model:value="reference" :aria-label="t('sheets-pivot-ui.sourceRangeLabel', '数据源')" @change="change" @press-enter="confirm" />
      </FormItem>
      <Alert v-if="error" type="error" :title="error" show-icon />
    </Form>
  </Modal>
</template>
