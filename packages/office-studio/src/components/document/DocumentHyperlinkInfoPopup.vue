<script setup lang="ts">
import { Alert, Button, Popover, Space, Tooltip, theme } from 'antdv-next'
import type { DocumentCanvasHyperlinkInfo, DocumentHyperlinkPopupAction } from '../../features/document/controllers/document-hyperlink-popup'

defineProps<{ info: DocumentCanvasHyperlinkInfo; position: { x: number; y: number } }>()
const emit = defineEmits<{ action: [action: DocumentHyperlinkPopupAction]; hold: []; leave: [] }>()
const { token } = theme.useToken()
</script>

<template>
  <Popover :open="true" placement="bottomLeft" :trigger="[]" title="链接">
    <template #content>
      <div class="hyperlink-info" data-document-hyperlink-info :style="{ color: token.colorText }" @pointerdown.stop
        @pointerenter="emit('hold')" @pointerleave="emit('leave')">
        <p class="hyperlink-label">{{ info.link.label }}</p>
        <p class="hyperlink-target" :style="{ color: token.colorTextSecondary }">{{ info.link.target }}</p>
        <Space wrap>
          <Button type="link" size="small" :disabled="info.disabled" @click="emit('action', 'open')">打开链接</Button>
          <Button size="small" :disabled="info.disabled || info.copying" :loading="info.copying" @click="emit('action', 'copy')">复制链接</Button>
          <Tooltip :title="info.reason"><span><Button size="small" :disabled="info.disabled || !info.editable" @click="emit('action', 'edit')">编辑</Button></span></Tooltip>
          <Tooltip :title="info.reason"><span><Button size="small" danger :disabled="info.disabled || !info.editable" @click="emit('action', 'remove')">移除</Button></span></Tooltip>
          <Button size="small" type="text" @click="emit('action', 'close')">关闭</Button>
        </Space>
        <Alert v-if="info.error" :title="info.error" type="error" show-icon />
      </div>
    </template>
    <span class="hyperlink-anchor" :style="{ left: `${position.x}px`, top: `${position.y}px` }" aria-hidden="true" />
  </Popover>
</template>

<style scoped>
.hyperlink-info { width: min(360px, calc(100vw - 48px)); max-height: calc(100dvh - 96px); overflow-x: hidden; overflow-y: auto; overscroll-behavior: contain; display: flex; flex-direction: column; gap: 8px; }
.hyperlink-label, .hyperlink-target { margin: 0; overflow-wrap: anywhere; white-space: pre-wrap; }
.hyperlink-anchor { position: absolute; width: 1px; height: 1px; pointer-events: none; }
</style>
