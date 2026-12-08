<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Alert, Button, Form, FormItem, Modal, Popconfirm, Select, Space, TypographyText, Upload } from 'antdv-next'
import type { WorkbookLinkUpdateMode } from '../../domain/sheet-external-links.ts'
import type { ExternalWorkbookLinkChange, WorkbookExternalLinkSummary } from '../../features/sheet-workbench/sheet-external-link-service.ts'

const props = defineProps<{ open: boolean; links: WorkbookExternalLinkSummary[]; mode: WorkbookLinkUpdateMode; busy: boolean; error: string;
  canOpenSource: boolean; startup?: boolean; resolverAvailable?: boolean }>()
const emit = defineEmits<{ close: []; closed: []; run: [change: ExternalWorkbookLinkChange | 'openSource' | 'refreshAllFiles', selection?: File | readonly File[]] }>()
const selected = ref<number>()
const chosen = computed(() => props.links.find(link => link.slot === selected.value))
const editable = computed(() => chosen.value?.kind === 'workbook')
const accessible = computed(() => props.links.filter(link => link.kind === 'workbook').map(link => link.slot))
const resolvable = computed(() => props.links.some(link => link.kind === 'workbook' && link.target))
const modes = [
  { label: '询问是否更新', value: 'userSet' }, { label: '总是更新', value: 'always' }, { label: '不更新', value: 'never' },
]
const choices = computed(() => props.links.map(link => ({ value: link.slot, label: `[${link.slot}] ${link.target ?? (link.kind === 'opaque' ? '其他链接类型' : '未设置源路径')}` })))
watch(() => [props.open, props.links] as const, ([open, links]) => {
  if (!open) selected.value = undefined
  else if (!links.some(link => link.slot === selected.value)) selected.value = links[0]?.slot
}, { immediate: true })
function localFile(kind: 'attach' | 'refresh' | 'changeSource' | 'openSource', file: File): false {
  if (props.busy) return false
  if (kind === 'openSource') emit('run', 'openSource', file)
  else if (kind === 'attach') emit('run', { kind, sourceName: file.name }, file)
  else if (selected.value !== undefined && editable.value) emit('run', { kind, slot: selected.value, sourceName: file.name }, file)
  return false
}
function updateMode(mode: unknown) {
  if (mode === 'userSet' || mode === 'always' || mode === 'never') emit('run', { kind: 'updateMode', mode })
}
function disconnect(slots: number[]) { if (slots.length) emit('run', { kind: 'break', slots }) }
function refreshAll(file: File, files: File[]): false {
  if (file === files[0] && !props.busy) emit('run', 'refreshAllFiles', files)
  return false
}
const accept = '.xlsx,.xlsm,.xlsb,.xls,.ods,.xml'
</script>

<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="open" title="工作簿外部链接" :width="625" :mask="{ closable: false }" :focusable="{ focusTriggerAfterClose: false }"
    @cancel="emit('close')" >
    <Form layout="vertical" :disabled="busy">
      <Alert v-if="startup" class="workbook-link-startup" type="warning" show-icon title="此工作簿包含其他文件的链接。"
        description="请只更新您信任的来源。若保持现有值，将继续使用文件保存的缓存。" />
      <FormItem label="链接">
        <Select v-model:value="selected" :options="choices" placeholder="当前工作簿没有外部链接" aria-label="外部工作簿链接" />
        <TypographyText v-if="chosen" type="secondary">
          {{ chosen.kind === 'opaque' ? '保留的原生链接，不作为工作簿数据读取。' : `${chosen.sheetCount} 张来源工作表，${chosen.cacheSheets} 张有缓存${chosen.refreshError ? '，原生记录报告过刷新错误' : ''}。` }}
        </TypographyText>
      </FormItem>
      <FormItem label="链接更新方式">
        <Select :value="mode" :options="modes" aria-label="链接更新方式" @update:value="updateMode" />
        <TypographyText type="secondary">“总是更新”会在打开后持续更新已授权来源；也可手动选择源文件更新。</TypographyText>
      </FormItem>
      <Space wrap>
        <Upload :accept="accept" :show-upload-list="false" :disabled="busy" :before-upload="file => localFile('attach', file)">
          <Button :disabled="busy">添加源文件</Button>
        </Upload>
        <Upload :accept="accept" :show-upload-list="false" :disabled="busy || !editable" :before-upload="file => localFile('refresh', file)">
          <Button :disabled="busy || !editable">更新所选链接</Button>
        </Upload>
        <Upload :accept="accept" multiple :show-upload-list="false" :disabled="busy || !accessible.length" :before-upload="refreshAll">
          <Button :disabled="busy || !accessible.length">更新全部链接</Button>
        </Upload>
        <Button v-if="resolverAvailable" :disabled="busy || !resolvable" @click="emit('run', { kind: 'refreshResolved' })">更新已授权链接</Button>
        <Upload :accept="accept" :show-upload-list="false" :disabled="busy || !editable" :before-upload="file => localFile('changeSource', file)">
          <Button :disabled="busy || !editable">更改源</Button>
        </Upload>
        <Upload v-if="canOpenSource" :accept="accept" :show-upload-list="false" :disabled="busy || !editable" :before-upload="file => localFile('openSource', file)">
          <Button :disabled="busy || !editable">打开本地源</Button>
        </Upload>
      </Space>
      <Alert v-if="error" class="workbook-link-error" type="error" show-icon :message="error" />
    </Form>
    <template #footer>
      <Space>
        <Popconfirm title="断开所选链接？" description="引用此链接的单元格公式将替换为现有计算结果。" :disabled="busy || !editable"
          ok-text="断开" cancel-text="取消" @confirm="selected !== undefined && disconnect([selected])">
          <Button danger :disabled="busy || !editable">断开所选链接</Button>
        </Popconfirm>
        <Popconfirm title="断开所有工作簿链接？" description="非工作簿链接会原样保留。" :disabled="busy || !accessible.length"
          ok-text="全部断开" cancel-text="取消" @confirm="disconnect(accessible)">
          <Button danger :disabled="busy || !accessible.length">断开全部</Button>
        </Popconfirm>
        <Button type="primary" @click="emit('close')">{{ busy ? '取消并关闭' : startup ? '保持现有值' : '关闭' }}</Button>
      </Space>
    </template>
  </Modal>
</template>
<style scoped>.workbook-link-error { margin-block-start: 12px; } .workbook-link-startup { margin-block-end: 12px; }</style>
