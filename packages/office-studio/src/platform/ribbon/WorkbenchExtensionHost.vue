<script setup lang="ts">
import { computed, inject, onBeforeUnmount, shallowRef, watch } from 'vue'
import { message } from 'antdv-next'
import { WorkbenchMenuRegistryKey } from './workbench-menu-registry'
import WorkbenchOverlay from './WorkbenchOverlay.vue'
const props = defineProps<{ unitId: string }>()
const registry = inject(WorkbenchMenuRegistryKey, undefined), token = shallowRef<symbol>()
const [messages, ContextHolder] = message.useMessage()
const shown = new Map<symbol, () => void>()
watch([() => registry?.value, () => props.unitId], ([owner, unitId], _before, cleanup) => {
  if (!owner) return
  const host = owner.ui.bindHost(unitId); token.value = host.token
  cleanup(() => host.dispose())
}, { immediate: true })
const active = computed(() => { const owner = registry?.value; if (!owner || !token.value) return false
  void owner.version.value; return owner.ui.ownsHost(props.unitId, token.value) })
const overlays = computed(() => { const owner = registry?.value; if (!owner) return []; void owner.version.value
  return active.value ? owner.ui.overlays.filter(entry => entry.unitId === props.unitId) : [] })
watch(() => { const owner = registry?.value; if (!owner) return []; void owner.version.value
  return active.value ? owner.ui.messages.filter(entry => entry.unitId === props.unitId) : []
}, entries => {
  for (const [key, close] of shown) if (!entries.some(entry => entry.token === key)) { shown.delete(key); close() }
  for (const entry of entries) if (!shown.has(entry.token)) {
    const owner = registry!.value!
    const close = messages.open({ key: entry.id, content: entry.content, type: entry.type ?? 'info', duration: entry.duration ?? 3,
      onClose: () => { if (shown.has(entry.token)) { shown.delete(entry.token); owner.ui.finishMessage(entry) } } })
    shown.set(entry.token, () => { close() })
  }
}, { immediate: true })
onBeforeUnmount(() => { const releases = [...shown.values()]; shown.clear(); for (const close of releases) close() })
</script>
<template>
  <ContextHolder />
  <template v-if="registry">
    <WorkbenchOverlay v-for="entry in overlays" :key="entry.token" :registry="registry" :entry="entry" />
  </template>
</template>
