<script setup lang="ts">
import { Drawer } from 'antdv-next'
import type { OfficeStudio } from '../../../api/office-studio'
import type { OfficeEmbeddedAnchor } from '../office-server-embedding'
import OfficeEmbeddedSheetTab from './OfficeEmbeddedSheetTab.vue'

defineProps<{ studio: OfficeStudio; unitId: string; anchor?: OfficeEmbeddedAnchor }>()
const emit = defineEmits<{ close: [] }>()
</script>

<template>
  <Drawer :open="!!anchor" title="嵌入文档" :size="1080" :destroy-on-hidden="true" @close="emit('close')">
    <OfficeEmbeddedSheetTab v-if="anchor" :key="anchor.embeddingId" :studio="studio" :unit-id="unitId"
      :tab="anchor" :active="true" class="office-embedding-drawer-content" />
  </Drawer>
</template>

<style scoped>
.office-embedding-drawer-content { height: 100%; }
</style>
