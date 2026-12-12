<script setup lang="ts">
import { Drawer } from 'antdv-next'

defineProps<{ mobile: boolean; locked: boolean }>()
const emit = defineEmits<{ close: [] }>()
</script>

<template>
  <Drawer v-if="mobile" open title="页面" placement="left" size="100%" :keyboard="!locked" :closable="!locked"
    :mask-closable="!locked" :focusable="{ focusTriggerAfterClose: false }" @close="emit('close')">
    <slot />
  </Drawer>
  <slot v-else />
</template>
