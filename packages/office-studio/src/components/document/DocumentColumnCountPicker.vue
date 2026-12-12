<script setup lang="ts">
import { ref } from 'vue'
import { Button } from 'antdv-next'

const props = defineProps<{ disabledCounts: number[] }>()
const emit = defineEmits<{ select: [count: number] }>()
const preview = ref(3)
const countAt = (slot: number) => Math.max(2, slot)
let committed = false
function choose(slot: number) {
  const count = countAt(slot)
  if (committed || props.disabledCounts.includes(count)) return
  committed = true
  emit('select', count)
}
</script>

<template>
  <section class="document-column-count" @mousedown.stop @click.stop>
    <div class="document-column-count__header"><span>选择栏数</span><strong>{{ preview }}</strong></div>
    <div class="document-column-count__slots" role="group" aria-label="选择栏数">
      <Button v-for="slot in 5" :key="slot" type="text" class="document-column-count__slot" :disabled="disabledCounts.includes(countAt(slot))"
        :aria-label="`插入 ${countAt(slot)} 栏`" @mouseenter="preview = countAt(slot)" @focus="preview = countAt(slot)"
        @mousedown.left.prevent.stop="choose(slot)" @click.stop="choose(slot)" @keydown.enter.stop @keydown.space.stop>
        <span class="document-column-count__bar" :class="{ filled: slot <= preview }" />
      </Button>
    </div>
  </section>
</template>

<style scoped>
.document-column-count { width: min(254px, calc(100vw - 80px)); padding-block: 8px; border-radius: 8px; background: var(--ant-color-bg-elevated, #fff); color: var(--ant-color-text, #1f2329); }
.document-column-count__header { display: flex; align-items: center; justify-content: space-between; font-size: 14px; line-height: 20px; margin-bottom: 22px; }
.document-column-count__header span { color: var(--ant-color-text-secondary, #4e5969); }
.document-column-count__header strong { font-weight: 500; text-align: right; min-width: 16px; }
.document-column-count__slots { display: flex; align-items: stretch; box-sizing: border-box; height: 158px; padding: 18px 18px 17px; border: 1px solid var(--ant-color-border, #dee0e3); border-radius: 2px; gap: 8px; }
.document-column-count__slots .document-column-count__slot { flex: 1; min-width: 0; height: 100%; padding: 0; border: 0; }
.document-column-count__bar { display: block; width: 100%; height: 100%; background: var(--ant-color-fill-tertiary, #edf0f4); transition: background-color 120ms ease; }
.document-column-count__bar.filled { background: var(--ant-color-primary-border-hover, #8fafef); }
</style>
