import type { OfficeComputeClient } from '../../../compute/client'
import { OFFICE_PASSWORD_ALGORITHMS, type OfficePasswordAlgorithm } from '../../../compute/office-password-protocol'
import { nativeDocumentReviewPasswordRequired, type NativeDocumentReviewProtection } from '../model/document-review-protection'

export interface DocumentReviewProtectionRuntime { signal?: AbortSignal; timeoutMs?: number }
export interface DocumentReviewProtectionOwner { unitId: string; revision: number; assertCurrent(): void }
const sidAlgorithms: Readonly<Partial<Record<number, OfficePasswordAlgorithm>>> = {
  1: 'MD2', 2: 'MD4', 3: 'MD5', 4: 'SHA-1', 12: 'SHA-256', 13: 'SHA-384', 14: 'SHA-512',
}
const invalidCredential = () => new Error('此文档的保护密码验证参数不完整或暂不支持。')
const encoder = new TextEncoder()

export function validateDocumentReviewPassword(password: string): void {
  if (typeof password !== 'string' || password.length > 15 || password.includes('\0')) throw new TypeError('文档保护密码最多为 15 个 UTF-16 字符，且不能含空字符。')
}

/** MS-OFFCRYPTO 2.3.7.4 (Method 2), MS-OE376 2.1.410. Word uses the uppercase,
 * little-endian verifier as UTF-16LE input to its salted hash. ONLYOFFICE SDK
 * 99dbe255 uses UTF-8 for the legacy preprocessor, and also verifies raw input.
 * Generate the standard XOR columns by advancing the CRC-16 polynomial. */
export function wordReviewVerifier(password: string, encoding: 'word' | 'onlyoffice' = 'word'): string {
  validateDocumentReviewPassword(password)
  const bytes = encoding === 'onlyoffice' ? encoder.encode(password).subarray(0, 15)
    : Uint8Array.from({ length: password.length }, (_, i) => password.charCodeAt(i) & 0xff || password.charCodeAt(i) >>> 8)
  const initial = [0xe1f0, 0x1d0f, 0xcc9c, 0x84c0, 0x110c, 0x0e10, 0xf1ce, 0x313e, 0x1872,
    0xe139, 0xd40f, 0x84f9, 0x280c, 0xa96a, 0x4ec3]
  const advance = (value: number) => ((value << 1) ^ (value & 0x8000 ? 0x1021 : 0)) & 0xffff
  const rotate = (value: number) => (value >>> 14 | value << 1) & 0x7fff
  let column = 0x1021, high = initial[bytes.length - 1] ?? 0, low = 0
  for (let i = bytes.length - 1; i >= 0; i--) {
    const byte = bytes[i]!
    low = rotate(low) ^ byte
    for (let bit = 0; bit < 8; ++bit, column = advance(column)) if (bit < 7 && byte & (1 << bit)) high ^= column
  }
  low = rotate(low) ^ bytes.length ^ 0xce4b
  return [low & 0xff, low >>> 8, high & 0xff, high >>> 8].map(byte => byte.toString(16).padStart(2, '0')).join('').toUpperCase()
}

function base64(bytes: Uint8Array): string { return btoa(String.fromCharCode(...bytes)) }
function decodeBase64(value: string): Uint8Array {
  try { return Uint8Array.from(atob(value), code => code.charCodeAt(0)) } catch { throw invalidCredential() }
}

function decimal(value: string | undefined, max: number): number | undefined {
  if (value === undefined || !/^\+?\d+$/u.test(value.trim())) return
  const result = Number(value)
  if (Number.isSafeInteger(result) && result <= max) return result
}

function readCredential(value: NativeDocumentReviewProtection): {
  algorithm: OfficePasswordAlgorithm; salt: Uint8Array; expected: Uint8Array; spinCount: number; named: boolean
} {
  if (value.algIdExt !== undefined || value.algIdEx !== undefined || value.cryptProviderTypeExt !== undefined) throw invalidCredential()
  const named = [value.algorithmName, value.hashValue, value.saltValue, value.spinCount].some(item => item !== undefined)
  const name = value.algorithmName?.trim().toUpperCase()
  const sid = decimal(value.cryptAlgorithmSid, 0x7fff_ffff)
  const algorithm = named ? (name && Object.hasOwn(OFFICE_PASSWORD_ALGORITHMS, name) ? name as OfficePasswordAlgorithm : undefined)
    : sid === undefined ? undefined : sidAlgorithms[sid]
  const spinCount = decimal(named ? value.spinCount : value.cryptSpinCount, named ? 10_000_000 : 5_000_000)
  const encodedSalt = named ? value.saltValue : value.salt
  const encodedHash = named ? value.hashValue : value.hash
  if (!algorithm || spinCount === undefined || !encodedSalt || !encodedHash) throw invalidCredential()
  const salt = decodeBase64(encodedSalt), expected = decodeBase64(encodedHash)
  if (!salt.length || salt.length > 256 || expected.length !== OFFICE_PASSWORD_ALGORITHMS[algorithm]) throw invalidCredential()
  return { algorithm, salt, expected, spinCount, named }
}

async function digest(client: OfficeComputeClient, seed: string, salt: Uint8Array, saltFirst: boolean,
  algorithm: OfficePasswordAlgorithm, spinCount: number, owner: DocumentReviewProtectionOwner,
  runtime: DocumentReviewProtectionRuntime): Promise<Uint8Array> {
  const passwordBytes = 2 * seed.length, input = new Uint8Array(passwordBytes + salt.length)
  const view = new DataView(input.buffer), start = saltFirst ? salt.length : 0
  input.set(salt, saltFirst ? 0 : passwordBytes)
  for (let i = 0; i < seed.length; i++) view.setUint16(start + 2 * i, seed.charCodeAt(i), true)
  try {
    owner.assertCurrent()
    const result = await client.submit({ kind: 'officePassword', input, params: { algorithm, spinCount, passwordBytes, saltBytes: salt.length } },
      { documentId: owner.unitId, modelRevision: owner.revision, ownership: 'transfer', signal: runtime.signal, timeoutMs: runtime.timeoutMs }).promise
    owner.assertCurrent()
    if (result.output.kind !== 'officePassword') throw invalidCredential()
    return result.output.hash
  } finally { if (input.byteLength) input.fill(0) }
}

export async function prepareDocumentReviewProtectionPassword(client: OfficeComputeClient, password: string,
  owner: DocumentReviewProtectionOwner, runtime: DocumentReviewProtectionRuntime): Promise<NativeDocumentReviewProtection> {
  validateDocumentReviewPassword(password)
  if (!password) return {}
  const salt = crypto.getRandomValues(new Uint8Array(16)), spinCount = 100_000
  const hash = await digest(client, wordReviewVerifier(password), salt, true, 'SHA-512', spinCount, owner, runtime)
  // MS-OI29500 2.1.402: the named ISO attributes use a salt prefix.
  return { algorithmName: 'SHA-512', spinCount: String(spinCount), saltValue: base64(salt), hashValue: base64(hash) }
}

export async function verifyDocumentReviewProtectionPassword(client: OfficeComputeClient, settings: NativeDocumentReviewProtection, password: string,
  owner: DocumentReviewProtectionOwner, runtime: DocumentReviewProtectionRuntime): Promise<boolean> {
  validateDocumentReviewPassword(password)
  if (!nativeDocumentReviewPasswordRequired(settings)) return true
  const { algorithm, salt, expected, spinCount, named } = readCredential(settings)
  if (!password) return false
  const standardSeed = wordReviewVerifier(password), onlyOfficeSeed = wordReviewVerifier(password, 'onlyoffice')
  const candidates = new Set([standardSeed, onlyOfficeSeed, password])
  // ONLYOFFICE CHash::hash2 uses salt before the seed. The documented Word
  // legacy verifier also occurs with the salt following its preprocessed seed.
  const attempts = named ? [] : [{ seed: standardSeed, saltFirst: false }]
  for (const seed of candidates) attempts.push({ seed, saltFirst: true })
  for (const { seed, saltFirst } of attempts) {
    const actual = await digest(client, seed, salt, saltFirst, algorithm, spinCount, owner, runtime)
    let difference = actual.length ^ expected.length
    for (let i = 0; i < expected.length; i++) difference |= expected[i]! ^ (actual[i] ?? 0)
    if (difference === 0) return true
  }
  return false
}
