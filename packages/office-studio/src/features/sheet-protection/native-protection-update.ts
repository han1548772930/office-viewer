import type { OfficeComputeClient } from '../../compute/client.ts'
import { normalizeNativeSheetProtection, type NativeSheetProtection } from '../../domain/sheet-native-protection.ts'
import type { NativeWorkbookProtection } from '../../domain/workbook-native-protection.ts'
import { hashSheetPassword, newSheetPasswordCredential, verifySheetPassword, type SheetNativePasswordRuntime } from './sheet-native-password.ts'

export interface NativeProtectionContext { unitId: string; revision: number; assertCurrent(): void }
export async function prepareNativeSheetProtection(client: OfficeComputeClient, old: NativeSheetProtection | undefined, protect: boolean,
  password: string, flags: NativeSheetProtection['flags'] | undefined, context: NativeProtectionContext, runtime: SheetNativePasswordRuntime): Promise<NativeSheetProtection | undefined> {
  context.assertCurrent()
  if (protect && old?.flags.sheet) throw new Error('请先撤销现有工作表保护。')
  if (!protect) {
    if (old && !await verifySheetPassword(client, old, password, context, runtime)) throw new Error('工作表保护密码不正确。')
    context.assertCurrent(); return undefined
  }
  const authored = normalizeNativeSheetProtection({ version: 1, flags: flags ?? {} })
  const protection: NativeSheetProtection = { version: 1, flags: { objects: true, scenarios: true, ...authored.flags, sheet: true } }
  if (password) {
    Object.assign(protection, newSheetPasswordCredential())
    protection.hashValue = await hashSheetPassword(client, password, protection, context, runtime)
  }
  context.assertCurrent(); return protection
}

/** Workbook and revision credentials are independent. Window locks share the
 * workbook credential and therefore require verification before extending it. */
export async function prepareNativeWorkbookProtection(client: OfficeComputeClient, old: NativeWorkbookProtection | undefined, protect: boolean,
  password: string, context: NativeProtectionContext, runtime: SheetNativePasswordRuntime): Promise<NativeWorkbookProtection> {
  context.assertCurrent()
  if (protect && old?.flags.structure) throw new Error('请先撤销现有工作簿结构保护。')
  const protection: NativeWorkbookProtection = { ...old, version: 1, flags: { ...old?.flags, structure: protect } }
  if (!protect || old?.flags.windows) {
    if (!await verifySheetPassword(client, old?.workbook ?? {}, password, context, runtime)) throw new Error('工作簿保护密码不正确。')
    if (!old?.flags.windows) delete protection.workbook
  } else if (password) {
    protection.workbook = newSheetPasswordCredential()
    protection.workbook.hashValue = await hashSheetPassword(client, password, protection.workbook, context, runtime)
  } else delete protection.workbook
  context.assertCurrent(); return protection
}
