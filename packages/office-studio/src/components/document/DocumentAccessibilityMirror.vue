<script setup lang="ts">
import { onBeforeUnmount, ref, watch } from 'vue'
import { documentAccessibilityAnnouncement, type DocumentAccessibilityState } from '../../features/document/accessibility/document-accessibility'

const props = defineProps<{ id: string; state?: DocumentAccessibilityState; active: boolean; composing: boolean }>()
const speech = ref('')
let previous: DocumentAccessibilityState | undefined, timer: ReturnType<typeof setTimeout> | undefined
// ONLYOFFICE reference: web-apps f79972a400c3a696490094961772d1f86fac1b82,
// apps/common/main/lib/util/ScreenReaderHelper.js. Independently implemented
// instance-owned announcements use a polite region, with IME and ACL invalidation.
watch(() => [props.state, props.active, props.composing] as const, ([state, active, composing]) => {
  clearTimeout(timer)
  if (!active || !state) { speech.value = ''; previous = undefined; return }
  if (state.restricted) { speech.value = state.context; previous = undefined; return }
  if (composing) { speech.value = ''; return }
  const announcement = documentAccessibilityAnnouncement(previous, state)
  previous = state; speech.value = ''
  timer = setTimeout(() => { if (props.active && !props.composing && props.state === state) speech.value = announcement }, 40)
}, { immediate: true, flush: 'sync' })
onBeforeUnmount(() => clearTimeout(timer))
</script>

<template>
  <div class="document-accessibility-mirror">
    <div :id="id" role="document" aria-label="当前文档位置">
      <template v-if="state">
        <p>{{ state.context }}。{{ state.selection }}</p>
        <div v-if="state.table && !state.restricted" role="table" :aria-rowcount="state.table.rows" :aria-colcount="state.table.columns" aria-label="当前表格单元格">
          <div role="row" :aria-rowindex="state.table.row">
            <div role="cell" :aria-colindex="state.table.column" :aria-rowspan="state.table.rowSpan" :aria-colspan="state.table.colSpan">
              <div :role="state.heading ? 'heading' : undefined" :aria-level="state.heading">{{ state.text }}</div>
            </div>
          </div>
        </div>
        <div v-else-if="!state.restricted" :role="state.heading ? 'heading' : undefined" :aria-level="state.heading">{{ state.text }}</div>
      </template>
    </div>
    <div role="status" aria-live="polite" aria-atomic="true">{{ speech }}</div>
  </div>
</template>

<style scoped>
.document-accessibility-mirror { position: absolute; width: 1px; height: 1px; padding: 0; margin: -1px; overflow: hidden; clip-path: inset(50%); white-space: pre-wrap; border: 0; pointer-events: none; }
</style>
