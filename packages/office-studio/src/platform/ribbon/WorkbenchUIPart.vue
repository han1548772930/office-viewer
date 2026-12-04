<script setup lang="ts">
import { computed, inject } from 'vue'
import { WorkbenchMenuRegistryKey, type WorkbenchUiPart } from './workbench-menu-registry'
const props = defineProps<{ part: WorkbenchUiPart; unitId?: string }>()
const registry = inject(WorkbenchMenuRegistryKey, undefined)
const entries = computed(() => {
  const owner = registry?.value
  if (!owner || !owner.isUIVisible(props.part)) return []
  void owner.version.value
  return owner.ui.parts.filter(entry => entry.part === props.part && (!entry.unitId || entry.unitId === props.unitId))
    .sort((a, b) => (a.order ?? 0) - (b.order ?? 0))
    .map(entry => ({ ...entry, resolved: typeof entry.component === 'string' ? owner.getComponent(entry.component) : entry.component }))
})
</script>
<template>
  <div v-if="entries.length" class="office-ui-part" :class="`office-ui-part--${part}`" :data-office-ui-part="part">
    <template v-for="entry in entries" :key="entry.token">
      <component :is="entry.resolved" v-if="entry.resolved" v-bind="entry.props" />
    </template>
  </div>
</template>
<style scoped>
.office-ui-part { flex: 0 0 auto; min-width: 0; }
.office-ui-part--header-menu, .office-ui-part--toolbar, .office-ui-part--footer, .office-ui-part--custom-footer { display: flex; align-items: center; gap: 8px; }
.office-ui-part--global, .office-ui-part--unit, .office-ui-part--floating { position: absolute; inset: 0; z-index: 20; pointer-events: none; }
.office-ui-part--global :deep(> *), .office-ui-part--unit :deep(> *), .office-ui-part--floating :deep(> *) { pointer-events: auto; }
</style>
