import type { OfficeComputeClient } from '../../compute/client.ts'
import type { CellRange, SpreadsheetSheet } from '../../domain/model.ts'
import { effectiveNativeEditableRanges, hasEditableRangePassword, nativeEditableRangeName, normalizeNativeEditableRanges, type NativeSheetEditableRange } from '../../domain/sheet-native-editable-ranges.ts'
import type { NativeProtectionContext } from './native-protection-update.ts'
import { hashSheetPassword, newSheetPasswordCredential, verifySheetPassword, type SheetNativePasswordRuntime } from './sheet-native-password.ts'

export type NativeEditableRangeChange = { kind: 'remove'; name: string }
  | { kind: 'save'; previousName?: string; name: string; ranges: CellRange[]; passwordMode?: 'keep' | 'replace' | 'clear' }

/** ONLYOFFICE WBProtection.onAllowRangesClick. These exceptions are authored
 * while the worksheet is unprotected; account-based rules remain separate. */
export async function prepareNativeEditableRangeChange(client: OfficeComputeClient, sheet: SpreadsheetSheet,
  input: NativeEditableRangeChange, password: string, context: NativeProtectionContext, runtime: SheetNativePasswordRuntime): Promise<NativeSheetEditableRange[]> {
  context.assertCurrent()
  if (sheet.nativeProtection?.flags.sheet === true) throw new Error('请先撤销工作表保护再管理可编辑区域。')
  const existing = sheet.nativeEditableRanges ?? []
  if (input.kind === 'remove') {
    const name = nativeEditableRangeName(input.name)
    return existing.filter(item => nativeEditableRangeName(item.name) !== name)
  }
  if (input.kind !== 'save' || typeof input.name !== 'string' || input.previousName !== undefined && typeof input.previousName !== 'string'
    || input.passwordMode !== undefined && !['keep', 'replace', 'clear'].includes(input.passwordMode)) throw new TypeError('可编辑区域命令无效。')
  const [authored] = normalizeNativeEditableRanges([{ name: input.name.trim(), ranges: input.ranges, extended: true }])
  const name = nativeEditableRangeName(authored!.name), previousName = input.previousName === undefined ? undefined : nativeEditableRangeName(input.previousName)
  const previous = previousName === undefined ? [] : existing.filter(item => nativeEditableRangeName(item.name) === previousName)
  if (previousName !== undefined && !previous.length) throw new Error('要修改的可编辑区域已不存在。')
  if (name !== previousName && existing.some(item => nativeEditableRangeName(item.name) === name)) throw new Error('可编辑区域名称不能重复。')
  let credential: NativeSheetEditableRange['credential']
  const mode = input.passwordMode ?? 'keep'
  if (mode === 'replace') {
    if (!password) throw new Error('新密码不能为空。无密码时请选择清除密码。')
    credential = newSheetPasswordCredential()
    credential.hashValue = await hashSheetPassword(client, password, credential, context, runtime)
  }
  context.assertCurrent()
  const update = (item: NativeSheetEditableRange): NativeSheetEditableRange => {
    const next = { ...item, name: authored!.name, ranges: authored!.ranges }
    if (mode === 'clear') delete next.credential
    else if (mode === 'replace') next.credential = credential
    return next
  }
  return normalizeNativeEditableRanges(previous.length
    ? existing.map(item => nativeEditableRangeName(item.name) === previousName ? update(item) : item)
    : [...existing, update(authored!)])
}

export async function verifyNativeEditableRange(client: OfficeComputeClient, sheet: SpreadsheetSheet, name: string, password: string,
  context: NativeProtectionContext, runtime: SheetNativePasswordRuntime): Promise<NativeSheetEditableRange> {
  context.assertCurrent()
  if (sheet.nativeProtection?.flags.sheet !== true || typeof name !== 'string') throw new Error('工作表没有可解锁的受密码保护区域。')
  const range = effectiveNativeEditableRanges(sheet.nativeEditableRanges).find(rule => nativeEditableRangeName(rule.name) === nativeEditableRangeName(name))
  if (!range || !hasEditableRangePassword(range)) throw new Error('该区域没有可用的密码凭据。')
  if (!await verifySheetPassword(client, range.credential!, password, context, runtime)) throw new Error('可编辑区域的密码不正确。')
  context.assertCurrent()
  return range
}
