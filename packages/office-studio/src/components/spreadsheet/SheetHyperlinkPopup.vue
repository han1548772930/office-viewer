<script setup lang="ts">
import { Button, Popover } from 'antdv-next'
defineProps<{ link: { x: number; y: number; target: string; display: string; tooltip?: string }; editable: boolean }>()
const emit = defineEmits<{ open: []; edit: []; enter: []; leave: [] }>()
</script>

<template>
  <Popover :open="true" placement="bottomLeft" :arrow="false" :auto-adjust-overflow="true">
    <span aria-hidden="true" class="canvas-hyperlink-popup-anchor" :style="{ left: `${link.x}px`, top: `${link.y}px` }" />
    <template #content>
      <div class="canvas-hyperlink-popup" @pointerenter="emit('enter')" @pointerleave="emit('leave')" @pointerdown.stop @keydown.stop>
        <Button type="link" :title="link.target" @click="emit('open')">{{ link.display || link.target }}</Button>
        <div v-if="link.tooltip" class="canvas-hyperlink-popup-tip">{{ link.tooltip }}</div>
        <Button v-if="editable" size="small" type="text" @click="emit('edit')">编辑超链接</Button>
      </div>
    </template>
  </Popover>
</template>

<style scoped>
.canvas-hyperlink-popup-anchor { position: absolute; width: 1px; height: 1px; pointer-events: none; }
.canvas-hyperlink-popup { max-width: min(360px, 80vw); display: flex; flex-direction: column; align-items: flex-start; }
.canvas-hyperlink-popup :deep(.ant-btn-link) { max-width: 100%; height: auto; padding-inline: 0; text-align: start; white-space: normal; overflow-wrap: anywhere; }
.canvas-hyperlink-popup-tip { white-space: pre-wrap; overflow-wrap: anywhere; }
</style>
