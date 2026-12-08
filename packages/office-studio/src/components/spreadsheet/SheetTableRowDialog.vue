<script setup lang="ts">
import { Button, Modal } from 'antdv-next'
withDefaults(defineProps<{ open: boolean; count: number; blocked: boolean; title?: string }>(), { title: '拆分合并并编辑表格' })
const emit = defineEmits<{ confirm: []; cancel: []; closed: [] }>()
</script>
<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="open" :title="title" :footer="null" :width="420" :keyboard="!blocked" @cancel="!blocked && emit('cancel')" >
    <p>移动区域需要拆分 {{ count }} 个跨越表格行带或列带的合并单元格。拆分和表格更改一起执行，一次撤销可恢复。</p>
    <div class="table-structure-actions"><Button :disabled="blocked" @click="emit('cancel')">取消</Button><Button type="primary" :disabled="blocked" @click="emit('confirm')">确认拆分并继续</Button></div>
  </Modal>
</template>
<style scoped>.table-structure-actions { display: flex; justify-content: flex-end; gap: 8px; }</style>
