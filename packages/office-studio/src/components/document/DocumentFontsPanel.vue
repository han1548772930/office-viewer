<script setup lang="ts">
import { computed, reactive, ref, shallowRef, watch } from 'vue'
import { Alert, Button, Form, FormItem, Input, InputNumber, Modal, Select, Upload, theme , TextArea } from 'antdv-next'
import type { DocumentModel } from '../../domain/model'
import { documentFontAssets, type DocumentFontAsset } from '../../features/document/fonts/document-font-assets'
import { createDocumentFontAsset } from '../../features/document/fonts/document-font-registry'
import { inspectDocumentFontFace } from '../../features/document/fonts/document-font-info'

const props = defineProps<{ open: boolean; model: DocumentModel; disabled?: boolean }>()
const emit = defineEmits<{ 'update:open': [open: boolean]; apply: [asset: DocumentFontAsset]; remove: [id: string]; closed: [] }>()
const { token } = theme.useToken()
const bytes = shallowRef<Uint8Array>(), filename = ref(''), loading = ref(false), error = ref(''), faceCount = ref(1)
const draft = reactive({ family: '', weight: 400, style: 'normal' as 'normal' | 'italic', faceIndex: 0, language: '', features: '', variations: '' })
let generation = 0
const assets = computed(() => {
  if (!props.open) return []
  try { return documentFontAssets(props.model) } catch (cause) { error.value = cause instanceof Error ? cause.message : String(cause); return [] }
})
watch(() => [props.open, props.model.id] as const, () => {
  generation++; bytes.value = undefined; filename.value = ''; error.value = ''; loading.value = false; faceCount.value = 1
  Object.assign(draft, { family: '', weight: 400, style: 'normal', faceIndex: 0, language: '', features: '', variations: '' })
})
async function choose(file: File): Promise<false> {
  if (props.disabled || !props.open) return false
  const token = ++generation, source = props.model
  error.value = ''; loading.value = true
  try {
    if (!file.size || file.size > 64 * 1024 * 1024) throw new RangeError('字体文件需大于0且不超过64MiB。')
    const value = new Uint8Array(await file.arrayBuffer()), info = inspectDocumentFontFace(value)
    if (token !== generation || !props.open || source !== props.model) return false
    bytes.value = value; filename.value = file.name; faceCount.value = info.faceCount
    draft.family = info.family ?? file.name.replace(/\.[^.]+$/, '').replace(/[\u0000-\u001f"'\\]/gu, '').slice(0, 256)
    draft.weight = info.weight; draft.style = info.style; draft.faceIndex = 0
  } catch (cause) { if (token === generation) error.value = cause instanceof Error ? cause.message : String(cause) }
  finally { if (token === generation) loading.value = false }
  return false
}
function selectFace(value: number | null) {
  if (!bytes.value || value === null || !Number.isSafeInteger(value)) return
  try {
    const info = inspectDocumentFontFace(bytes.value, value)
    draft.faceIndex = value; draft.family = info.family ?? draft.family; draft.weight = info.weight; draft.style = info.style; error.value = ''
  } catch (cause) { error.value = cause instanceof Error ? cause.message : String(cause) }
}
async function apply() {
  if (!bytes.value || props.disabled || !props.open || loading.value) return
  const token = ++generation, source = props.model, input = bytes.value
  error.value = ''; loading.value = true
  try {
    const variations: unknown = draft.variations.trim() ? JSON.parse(draft.variations) : undefined
    if (variations !== undefined && !Array.isArray(variations)) throw new TypeError('变量轴必须是 tag/value 对象数组。')
    const asset = await createDocumentFontAsset(input, draft.family, { weight: draft.weight, style: draft.style, faceIndex: draft.faceIndex,
      ...(draft.language.trim() ? { language: draft.language.trim() } : {}),
      ...(draft.features.trim() ? { features: draft.features.split(/\r?\n/u).map(value => value.trim()).filter(Boolean) } : {}),
      ...(variations ? { variations: variations as Array<{ tag: string; value: number }> } : {}) })
    if (token !== generation || !props.open || props.disabled || source !== props.model) return
    emit('apply', asset)
  } catch (cause) { if (token === generation) error.value = cause instanceof Error ? cause.message : String(cause) }
  finally { if (token === generation) loading.value = false }
}
</script>

<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="open" title="文档字体资源" :width="800" :focus-trigger-after-close="false" @cancel="emit('update:open', false)">
    <Alert v-if="error" type="error" show-icon :message="error" />
    <div class="font-assets">
      <div v-for="asset in assets" :key="asset.id" class="font-asset" :style="{ borderColor: token.colorBorderSecondary }">
        <span>{{ asset.family }} · {{ asset.weight }} · {{ asset.style === 'italic' ? '斜体' : '常规' }}</span>
        <Button type="text" danger :disabled="disabled || loading" @click="emit('remove', asset.id)">移除资源</Button>
      </div>
    </div>
    <Form :model="draft" layout="vertical" :disabled="disabled || loading" @finish="apply">
      <FormItem label="字体文件">
        <Upload accept=".ttf,.otf,.ttc,.otc" :show-upload-list="false" :before-upload="choose"><Button :loading="loading" :disabled="disabled">选择字体文件</Button></Upload>
        <span class="font-file" :style="{ color: token.colorTextSecondary }">{{ filename }}</span>
      </FormItem>
      <FormItem label="字族名称" name="family" :rules="[{ required: true, message: '请输入字族名称。' }]"><Input v-model:value="draft.family" :maxlength="256" /></FormItem>
      <div class="font-grid">
        <FormItem label="字重" name="weight"><InputNumber v-model:value="draft.weight" :min="1" :max="1000" :precision="0" /></FormItem>
        <FormItem label="样式" name="style"><Select v-model:value="draft.style" :options="[{ value: 'normal', label: '常规' }, { value: 'italic', label: '斜体' }]" /></FormItem>
        <FormItem label="集合字面索引" name="faceIndex"><InputNumber :value="draft.faceIndex" :min="0" :max="faceCount - 1" :precision="0" @change="selectFace" /></FormItem>
      </div>
      <FormItem label="语言" name="language"><Input v-model:value="draft.language" placeholder="例如 ar、zh-Hans" :maxlength="128" /></FormItem>
      <FormItem label="OpenType 特性（每行一个）" name="features"><TextArea v-model:value="draft.features" :rows="2" placeholder="liga=1&#10;kern=1" /></FormItem>
      <FormItem label="变量字体轴" name="variations"><TextArea v-model:value="draft.variations" :rows="2" placeholder='[{"tag":"wght","value":400}]' /></FormItem>
      <Button type="primary" html-type="submit" :disabled="disabled || !bytes" :loading="loading">加入文档</Button>
    </Form>
    <template #footer><Button @click="emit('update:open', false)">关闭</Button></template>
  </Modal>
</template>

<style scoped>
.font-assets { max-height: 180px; overflow: auto; margin-block: 8px 16px; }
.font-asset { display: flex; align-items: center; justify-content: space-between; gap: 12px; padding-block: 6px; border-block-end: 1px solid; }
.font-grid { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 12px; }
.font-file { margin-inline-start: 12px; }
</style>
