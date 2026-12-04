import type { OfficeComputeClient } from '../../compute/client.ts'
import { OFFICE_PASSWORD_ALGORITHMS, type OfficePasswordAlgorithm } from '../../compute/office-password-protocol.ts'
import type { NativeSheetProtection } from '../../domain/sheet-native-protection.ts'

export interface SheetNativePasswordRuntime { signal?: AbortSignal; timeoutMs?: number }

export function validateSheetPassword(password: string): void {
  if (typeof password !== 'string' || password.length > 255 || password.includes('\0')) throw new TypeError('密码不能超过 255 个 UTF-16 字符或包含空字符。')
}
/** ECMA legacy verifier, matching ONLYOFFICE XORCrypt::lclGetHash. */
export function legacySheetPasswordHash(password: string): string {
  validateSheetPassword(password)
  let hash = password.length ? password.length ^ 0xce4b : 0
  for (let index = 0; index < password.length; index++) {
    const unit = password.charCodeAt(index), value = unit & 0xff || unit >>> 8, rotate = (index + 1) % 15
    hash ^= (value << rotate | value >>> (15 - rotate)) & 0x7fff
  }
  return (hash & 0xffff).toString(16).toUpperCase().padStart(4, '0')
}
function base64(bytes: Uint8Array): string { return btoa(String.fromCharCode(...bytes)) }
function decode(value: string): Uint8Array { return Uint8Array.from(atob(value), char => char.charCodeAt(0)) }

export async function hashSheetPassword(client: OfficeComputeClient, password: string, credential: Pick<NativeSheetProtection, 'algorithmName' | 'saltValue' | 'spinCount'>,
  context: { unitId: string; revision: number; assertCurrent(): void }, runtime: SheetNativePasswordRuntime = {}): Promise<string> {
  validateSheetPassword(password)
  const { algorithmName, saltValue, spinCount } = credential
  if (!algorithmName || !Object.hasOwn(OFFICE_PASSWORD_ALGORITHMS, algorithmName) || !saltValue || spinCount === undefined) throw new TypeError('原生保护密码算法或参数不完整。')
  const salt = decode(saltValue), input = new Uint8Array(salt.length + password.length * 2)
  input.set(salt)
  const view = new DataView(input.buffer)
  for (let index = 0; index < password.length; index++) view.setUint16(salt.length + index * 2, password.charCodeAt(index), true)
  context.assertCurrent()
  try {
    const result = await client.submit({ kind: 'officePassword', input, params: { algorithm: algorithmName as OfficePasswordAlgorithm,
      spinCount, saltBytes: salt.length, passwordBytes: password.length * 2 } }, { documentId: context.unitId, modelRevision: context.revision,
      ownership: 'transfer', signal: runtime.signal, timeoutMs: runtime.timeoutMs }).promise
    context.assertCurrent()
    if (result.output.kind !== 'officePassword') throw new Error('密码计算返回了错误的任务类型。')
    return base64(result.output.hash)
  } finally { if (input.byteLength) input.fill(0) }
}

export function newSheetPasswordCredential(): Pick<NativeSheetProtection, 'algorithmName' | 'saltValue' | 'spinCount'> {
  return { algorithmName: 'SHA-512', saltValue: base64(crypto.getRandomValues(new Uint8Array(16))), spinCount: 100_000 }
}
export async function verifySheetPassword(client: OfficeComputeClient, protection: Pick<NativeSheetProtection, 'legacyPasswordHash' | 'algorithmName' | 'hashValue' | 'saltValue' | 'spinCount'>, password: string,
  context: { unitId: string; revision: number; assertCurrent(): void }, runtime?: SheetNativePasswordRuntime): Promise<boolean> {
  validateSheetPassword(password)
  // Modern fields take priority; an incomplete or unknown modern credential
  // must never fall through to an absent/weaker legacy verifier.
  if (protection.algorithmName !== undefined || protection.hashValue !== undefined || protection.saltValue !== undefined || protection.spinCount !== undefined) {
    const computed = decode(await hashSheetPassword(client, password, protection, context, runtime))
    const expected = protection.hashValue ? decode(protection.hashValue) : new Uint8Array()
    let difference = computed.length ^ expected.length
    for (let index = 0; index < computed.length; index++) difference |= computed[index]! ^ (expected[index] ?? 0)
    return difference === 0
  }
  return protection.legacyPasswordHash === undefined || Number.parseInt(legacySheetPasswordHash(password), 16) === Number.parseInt(protection.legacyPasswordHash, 16)
}
