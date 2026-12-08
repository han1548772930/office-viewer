<script setup lang="ts">
import { computed, onUnmounted, ref, shallowRef, watch } from 'vue'
import { Alert, Checkbox, Form, FormItem, InputPassword, Modal, Select } from 'antdv-next'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { nativeSheetRestriction, type NativeSheetProtectionFlag } from '../../domain/sheet-native-protection.ts'
import { captureSheetProtectionUiHost, type SheetProtectionStandaloneContext, type SheetProtectionUiHost } from './sheet-protection-ui-host.ts'
import type { NativeWorkbookProtectionTarget } from '../../domain/workbook-native-protection.ts'

const props = withDefaults(defineProps<{ open: boolean; studio?: OfficeStudio; unitId: string; sheetId: string;
  scope?: 'sheet' | 'workbook'; active?: boolean; standalone?: SheetProtectionStandaloneContext }>(), { scope: 'sheet', active: true })
const emit = defineEmits<{ 'update:open': [boolean]; applied: []; 'restore-focus': [] }>()
const password = ref(''), confirm = ref(''), busy = ref(false), error = ref('')
const allowed = ref<Partial<Record<NativeSheetProtectionFlag, boolean>>>({})
const host = shallowRef<SheetProtectionUiHost>()
const workbookTarget = ref<NativeWorkbookProtectionTarget>('structure')
const workbookTargets = [{ value: 'structure', label: '工作簿结构' }, { value: 'windows', label: '工作簿窗口' }, { value: 'revisions', label: '工作簿修订' }]
const protectedSheet = computed(() => props.scope === 'workbook' ? host.value?.model.nativeProtection?.flags[workbookTarget.value] === true : host.value?.sheet.nativeProtection?.flags.sheet === true)
const title = computed(() => `${protectedSheet.value ? '撤销' : ''}${props.scope === 'workbook' ? workbookTargets.find(item => item.value === workbookTarget.value)!.label : '工作表'}保护`)
const sharedPassword = computed(() => props.scope === 'workbook' && !protectedSheet.value && workbookTarget.value !== 'revisions'
  && host.value?.model.nativeProtection?.flags[workbookTarget.value === 'structure' ? 'windows' : 'structure'] === true)
const canApply = computed(() => !!host.value?.current() && host.value.permissions()[protectedSheet.value ? 'manageProtect' : 'createProtect'])
const options: Array<[NativeSheetProtectionFlag, string]> = [
  ['selectLockedCells', '选择锁定的单元格'], ['selectUnlockedCells', '选择未锁定的单元格'], ['formatCells', '设置单元格格式'],
  ['formatColumns', '设置列格式'], ['formatRows', '设置行格式'], ['insertColumns', '插入列'], ['insertRows', '插入行'],
  ['insertHyperlinks', '插入超链接'], ['deleteColumns', '删除列'], ['deleteRows', '删除行'], ['sort', '排序'],
  ['autoFilter', '使用现有自动筛选'], ['pivotTables', '使用数据透视表'], ['objects', '编辑对象'], ['scenarios', '编辑方案'],
]
let controller: AbortController | undefined
watch(() => [props.open, props.unitId, props.sheetId, props.studio, props.active, props.scope] as const, () => {
  controller?.abort(); password.value = ''; confirm.value = ''; error.value = ''; busy.value = false
  workbookTarget.value = 'structure'
  host.value?.revoke(); host.value = undefined
  if (!props.open || !props.active) return
  host.value = captureSheetProtectionUiHost({ studio: () => props.studio, workbookId: () => props.unitId, sheetId: () => props.sheetId, active: () => props.active && props.open }, props.standalone)
  const protection = host.value?.sheet.nativeProtection ?? { version: 1 as const, flags: { sheet: true, objects: true, scenarios: true } }
  allowed.value = Object.fromEntries(options.map(([flag]) => [flag, !nativeSheetRestriction(protection, flag)]))
}, { immediate: true })
onUnmounted(() => { controller?.abort(); host.value?.revoke() })
watch(workbookTarget, () => { password.value = ''; confirm.value = ''; error.value = '' })
function close() { controller?.abort(); host.value?.revoke(); password.value = ''; confirm.value = ''; emit('update:open', false) }
async function apply() {
  const target = host.value
  if (busy.value || !target || !canApply.value) return
  if (!protectedSheet.value && !sharedPassword.value && password.value !== confirm.value) { error.value = '两次输入的密码不一致。'; return }
  const current = controller = new AbortController(), protect = !protectedSheet.value
  busy.value = true; error.value = ''
  try {
    const flags = Object.fromEntries(options.map(([flag]) => [flag, !allowed.value[flag]]))
    const changed = await target.executeNative(props.scope, protect, password.value, flags, current.signal, workbookTarget.value)
    if (controller !== current || current.signal.aborted) return
    if (changed) emit('applied')
    close()
  } catch (reason) { if (controller === current && !current.signal.aborted) error.value = reason instanceof Error ? reason.message : String(reason) }
  finally { if (controller === current) busy.value = false }
}
</script>

<template>
  <Modal :closable="{ afterClose: () => emit('restore-focus') }" :open="open" :title="title" :confirm-loading="busy" :ok-button-props="{ disabled: !canApply }" :mask="{ closable: false }" :focusable="{ focusTriggerAfterClose: false }"
    :ok-text="protectedSheet ? '撤销保护' : '保护'" cancel-text="取消" @ok="apply" @cancel="close" >
    <Form layout="vertical" @finish="apply">
      <FormItem v-if="scope === 'workbook'" label="保护类型"><Select v-model:value="workbookTarget" :options="workbookTargets" :disabled="busy" /></FormItem>
      <FormItem label="密码" :help="sharedPassword ? '结构与窗口共用密码，请输入已有的工作簿保护密码。' : protectedSheet ? undefined : '留空时不设置密码。'">
        <InputPassword v-model:value="password" :maxlength="255" :disabled="busy" autocomplete="new-password" />
      </FormItem>
      <FormItem v-if="!protectedSheet && !sharedPassword" label="确认密码"><InputPassword v-model:value="confirm" :maxlength="255" :disabled="busy" autocomplete="new-password" /></FormItem>
      <FormItem v-if="!protectedSheet && scope === 'sheet'" label="允许此工作表的用户进行">
        <div class="sheet-native-permissions"><Checkbox v-for="[flag, label] in options" :key="flag" v-model:checked="allowed[flag]" :disabled="busy">{{ label }}</Checkbox></div>
      </FormItem>
      <Alert v-if="error" type="error" show-icon :message="error" />
    </Form>
  </Modal>
</template>

<style scoped>
.sheet-native-permissions { display: grid; gap: 8px; grid-template-columns: repeat(2, minmax(0, 1fr)); }
</style>
