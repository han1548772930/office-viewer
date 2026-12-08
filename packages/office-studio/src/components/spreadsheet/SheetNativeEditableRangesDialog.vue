<script setup lang="ts">
import { computed, onUnmounted, ref, shallowRef, watch } from 'vue'
import { Alert, Button, Form, FormItem, Input, InputPassword, Modal, Popconfirm, Select, Space } from 'antdv-next'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { CellRange } from '../../domain/model.ts'
import { hasEditableRangePassword } from '../../domain/sheet-native-editable-ranges.ts'
import { parseSheetA1Range } from '../../features/sheet-workbench/sheet-a1-reference.ts'
import { columnLabel } from '../../features/sheet-workbench/sheet-workbench.ts'
import type { NativeEditableRangeChange } from '../../features/sheet-protection/native-editable-range-update.ts'
import { captureSheetProtectionUiHost, type SheetProtectionStandaloneContext, type SheetProtectionUiHost } from './sheet-protection-ui-host.ts'

const props = defineProps<{
  open: boolean; mode: 'manage' | 'unlock'; active: boolean; unitId: string; sheetId: string
  studio?: OfficeStudio; standalone?: SheetProtectionStandaloneContext; selection: CellRange[]; unlockNames?: string[]
}>()
const emit = defineEmits<{ 'update:open': [value: boolean]; changed: []; unlocked: []; closed: [] }>()
const host = shallowRef<SheetProtectionUiHost>()
const selected = ref(''), name = ref(''), addresses = ref(''), password = ref(''), confirm = ref(''), error = ref(''), busy = ref(false)
const passwordMode = ref<'keep' | 'replace' | 'clear'>('keep')
const rules = computed(() => host.value?.editableRanges() ?? [])
const options = computed(() => rules.value.filter(rule => props.mode === 'manage'
  || props.unlockNames?.includes(rule.name) && hasEditableRangePassword(rule)).map(rule => ({ value: rule.name, label: rule.name })))
const chosen = computed(() => rules.value.find(rule => rule.name === selected.value))
const sheetLocked = computed(() => host.value?.sheet.nativeProtection?.flags.sheet === true)
const manageable = computed(() => !!host.value?.current() && !sheetLocked.value && !props.studio?.isReadOnly
  && host.value.permissions()[chosen.value ? 'manageProtect' : 'createProtect'])
const canSubmit = computed(() => props.mode === 'unlock' ? !!host.value?.current() && !!selected.value && !props.studio?.isReadOnly : manageable.value)
let pending: AbortController | undefined

function capture() {
  pending?.abort(); pending = undefined
  host.value?.revoke(); host.value = undefined
  busy.value = false; selected.value = ''; resetSecrets(); error.value = ''
  if (!props.open || !props.active) return
  host.value = captureSheetProtectionUiHost({ studio: () => props.studio, workbookId: () => props.unitId,
    sheetId: () => props.sheetId, active: () => props.active && props.open }, props.standalone)
  select(props.mode === 'unlock' ? options.value[0]?.value ?? '' : '')
}
watch(() => [props.open, props.mode, props.studio, props.unitId, props.sheetId, props.active] as const, capture, { immediate: true })
onUnmounted(() => { pending?.abort(); host.value?.revoke(); resetSecrets() })

function notation(ranges: CellRange[]): string {
  return ranges.map(range => {
    const first = `${columnLabel(range.startCol)}${range.startRow + 1}`, last = `${columnLabel(range.endCol)}${range.endRow + 1}`
    return first === last ? first : `${first}:${last}`
  }).join(' ')
}
function parseRanges(): CellRange[] {
  const picked = addresses.value.trim().split(/[\s,;]+/u)
  if (!picked[0] || picked.length > 128 || picked.some(token => token.includes('!'))) throw new Error('请输入当前工作表的 A1 地址（最多 128 个区域）。')
  return picked.map(value => {
    const range = parseSheetA1Range(value)
    return { startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn }
  })
}
function resetSecrets() { password.value = ''; confirm.value = ''; passwordMode.value = 'keep' }
function select(value?: string) {
  selected.value = value ?? ''; resetSecrets(); error.value = ''
  if (props.mode === 'unlock') return
  name.value = chosen.value?.name ?? ''; addresses.value = notation(chosen.value?.ranges ?? props.selection)
}
function close() { pending?.abort(); host.value?.revoke(); resetSecrets(); emit('update:open', false) }
async function submit(remove = false) {
  const target = host.value
  if (!target || !canSubmit.value || busy.value) return
  const signal = pending = new AbortController(), unlocking = props.mode === 'unlock'
  busy.value = true; error.value = ''
  try {
    const mode = passwordMode.value
    if (!unlocking && !remove && mode === 'replace' && password.value !== confirm.value) throw new Error('两次输入的密码不一致。')
    const change: NativeEditableRangeChange | { kind: 'unlock'; name: string } = unlocking ? { kind: 'unlock', name: selected.value }
      : remove ? { kind: 'remove', name: selected.value }
        : { kind: 'save', previousName: selected.value || undefined, name: name.value, ranges: parseRanges(), passwordMode: mode }
    const applied = await target.executeEditableRange(change, unlocking || mode === 'replace' ? password.value : '', signal.signal)
    if (signal !== pending || signal.signal.aborted) return
    if (unlocking) { if (applied) emit('unlocked'); close(); return }
    if (applied) emit('changed')
    if (host.value === target) capture()
  } catch (reason) { if (signal === pending && !signal.signal.aborted) error.value = reason instanceof Error ? reason.message : String(reason) }
  finally { if (signal === pending) busy.value = false }
}
</script>

<template>
  <Modal :open="open" :title="mode === 'unlock' ? '解锁可编辑区域' : '允许编辑区域'" :confirm-loading="busy"
    :ok-button-props="{ disabled: !canSubmit }" :ok-text="mode === 'unlock' ? '解锁' : '保存区域'" cancel-text="关闭"
    :mask="{ closable: false }" :focusable="{ focusTriggerAfterClose: false }" :closable="{ afterClose: () => emit('closed') }"
    @ok="() => submit()" @cancel="close">
    <Form layout="vertical" @finish="() => submit()">
      <Alert v-if="mode === 'manage' && sheetLocked" show-icon type="info" message="撤销工作表保护后可新增、修改或删除区域。" />
      <FormItem label="区域">
        <Select :value="selected || undefined" :options="options" :disabled="busy || mode === 'unlock' && options.length < 2" :allow-clear="mode === 'manage'"
          :placeholder="mode === 'manage' ? '选择已有区域，或者新增' : '选择要解锁的区域'" @change="select" />
      </FormItem>
      <template v-if="mode === 'manage'">
        <FormItem label="区域名称"><Input v-model:value="name" :maxlength="255" :disabled="!manageable || busy" /></FormItem>
        <FormItem label="单元格范围" help="使用 A1 地址，多个区域用空格分隔。">
          <Input v-model:value="addresses" :maxlength="4096" :disabled="!manageable || busy" />
          <Space><Button size="small" :disabled="!manageable || busy || !selection.length" @click="addresses = notation(selection)">使用当前选区</Button>
            <Popconfirm v-if="chosen" title="移除这个可编辑区域？" @confirm="() => submit(true)">
              <Button danger size="small" :disabled="!manageable || busy">移除区域</Button>
            </Popconfirm>
          </Space>
        </FormItem>
        <Alert v-if="chosen?.securityDescriptors?.length" show-icon type="warning" message="已保留原生 Windows 安全描述符；它们不会映射成当前应用的用户权限。" />
        <FormItem label="区域密码"><Select v-model:value="passwordMode" :disabled="!manageable || busy"
          :options="[{ value: 'keep', label: '不修改密码' }, { value: 'replace', label: '设置密码' }, { value: 'clear', label: '清除密码' }]" /></FormItem>
      </template>
      <FormItem v-if="mode === 'unlock' || passwordMode === 'replace'" label="密码"><InputPassword v-model:value="password" :maxlength="255" :disabled="busy" autocomplete="new-password" /></FormItem>
      <FormItem v-if="mode === 'manage' && passwordMode === 'replace'" label="确认密码"><InputPassword v-model:value="confirm" :maxlength="255" :disabled="busy" autocomplete="new-password" /></FormItem>
      <Alert v-if="error" show-icon type="error" :message="error" />
    </Form>
  </Modal>
</template>
