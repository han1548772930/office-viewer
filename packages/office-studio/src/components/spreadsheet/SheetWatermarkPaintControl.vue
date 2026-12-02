<script setup lang="ts">
import { computed, onBeforeUnmount, ref, watch } from 'vue'
import { Button, Space } from 'antdv-next'
import type { SheetWatermarkTextPaint } from '../../domain/sheet-watermark.ts'
import type { SheetShapePatch } from '../../features/sheet-shapes/sheet-shape-authoring.ts'
import { prepareSheetImageFiles } from '../../features/sheet-images/sheet-image-io.ts'
import { normalizeSheetWatermarkTextPaint } from '../../features/sheet-watermark/sheet-watermark-paint-model.ts'
import SheetShapeFormatPanel from './SheetShapeFormatPanel.vue'
const props = defineProps<{ value?: SheetWatermarkTextPaint; color: string; width: number; height: number; disabled: boolean }>()
const emit = defineEmits<{ 'update:value': [value: SheetWatermarkTextPaint | undefined] }>()
const open = ref(false), busy = ref(false), error = ref(''); let generation = 0, controller: AbortController | undefined
const shape = computed(() => ({ id: 'watermark-paint-editor', source: { kind: 'preset' as const, preset: 'rect' },
  geometry: { width: Math.max(1, props.width), height: Math.max(1, props.height), matrix: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } },
  shapeData: { version: 1 as const, ...props.value, fill: props.value?.fill ?? { kind: 'solid' as const, color: props.color },
    stroke: props.value?.stroke ?? { width: 0, fill: { kind: 'none' as const } } } }))
function cancel(): void { generation++; controller?.abort(); controller = undefined; busy.value = false }
watch(() => props.disabled, disabled => { if (disabled) cancel() })
watch(() => props.value, cancel)
watch(open, value => { if (!value) cancel() })
onBeforeUnmount(cancel)
function patch(value: SheetShapePatch): void {
  if (props.disabled || !open.value || !value.shapeData) return
  const { version: _version, ...paint } = value.shapeData
  emit('update:value', normalizeSheetWatermarkTextPaint(paint))
}
async function picture(files: readonly File[]): Promise<void> {
  if (props.disabled || !open.value) return
  cancel(); controller = new AbortController(); const signal = controller.signal, current = generation
  busy.value = true; error.value = ''
  try {
    const [resource] = await prepareSheetImageFiles(files, { signal, current: () => generation === current && open.value && !props.disabled })
    if (!resource || signal.aborted || generation !== current || props.disabled || !open.value) return
    if (!['image/png', 'image/jpeg', 'image/gif', 'image/bmp', 'image/webp'].includes(resource.mimeType)) throw new TypeError('请选择 PNG、JPEG、GIF、BMP 或 WebP 图片。')
    emit('update:value', normalizeSheetWatermarkTextPaint({ ...props.value, fill: { kind: 'picture', picture: { resource, mode: 'stretch' } } }))
  } catch (cause) { if (!signal.aborted && generation === current) error.value = cause instanceof Error ? cause.message : String(cause) }
  finally { if (generation === current) busy.value = false }
}
function clear(): void { if (!props.disabled) emit('update:value', undefined) }
</script>
<template>
  <Space wrap><Button :disabled="disabled" @click="open = true">填充、轮廓和效果</Button><Button :disabled="disabled || !value" @click="clear">恢复普通文字</Button></Space>
  <SheetShapeFormatPanel :open="open" :shape="shape" paint-only :show-placement="false" :disabled="disabled" :busy="busy" :error="error" @patch="patch" @picture="picture" @close="open = false" />
</template>
