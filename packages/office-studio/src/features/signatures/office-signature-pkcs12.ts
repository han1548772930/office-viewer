import type { LoadedWasmModule, WriterWasmModule } from '../../parser/wasm-modules.ts'
import { isSignatureWasmInspection } from '../../parser/wasm-modules.ts'
import { readBoundaryCopyStats, requireIndependentOutput, requireMatchingWasmResult } from '../../platform/wasm/task-protocol.ts'
import type { BoundaryCopyStats, WasmTaskControl } from '../../platform/wasm/task-protocol.ts'
import { signatureInspectionMetadata, signatureMaterialBytes } from './office-signature-material.ts'
import { signOfficeSignatureMaterial } from './office-signature-crypto.ts'
import { officePackageBase64 } from './office-signature-source.ts'
import { OfficeSignatureError } from './office-signature-types.ts'
import type { OfficeCertificateMaterial, OfficeSignatureAlgorithm } from './office-signature-types.ts'

/** Select a real matching identity; bag attributes are not proof of ownership.
 * Each probe is a fixed public challenge, never document content. Private bytes
 * are wiped by WebCrypto import and all WASM owners are freed on every exit. */
export async function decodePkcs12SigningIdentity(writer: LoadedWasmModule<WriterWasmModule>, input: Uint8Array,
  password: Uint8Array, keyIndex: number, context: WasmTaskControl, account: (stats: BoundaryCopyStats) => void,
  assembly: { copies: number; bytes: number }): Promise<{ privateKey: Uint8Array; certificates: Uint8Array }> {
  const owner = await writer.module.decode_signature_pkcs12(input, password, context)
  if (!owner || typeof owner.copy_key !== 'function' || typeof owner.copy_certificate !== 'function' || typeof owner.metadata !== 'function' || typeof owner.free !== 'function') {
    if (owner && typeof owner.free === 'function') owner.free()
    throw new OfficeSignatureError('WASM_API_MISSING', 'PFX 解码结果缺少所有权接口。')
  }
  let selectedKey: Uint8Array | undefined, result: { privateKey: Uint8Array; certificates: Uint8Array } | undefined
  try {
    const metadata = requireMatchingWasmResult(owner.metadata(), context)
    if (!Array.isArray(metadata.keyNames) || !metadata.keyNames.length || metadata.keyNames.length > 16
      || !metadata.keyNames.every(name => typeof name === 'string' && name.length <= 1024)
      || !Array.isArray(metadata.certificateLengths) || !metadata.certificateLengths.length || metadata.certificateLengths.length > 32
      || !metadata.certificateLengths.every(length => Number.isSafeInteger(length) && Number(length) > 0 && Number(length) <= 256 * 1024)
      || typeof metadata.macVerified !== 'boolean') throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', 'PFX 元数据无效。')
    if (keyIndex >= metadata.keyNames.length) throw new OfficeSignatureError('SIGNATURE_INVALID_KEY', `PFX 只有 ${metadata.keyNames.length} 个私钥。`)
    const certificates: Array<{ der: Uint8Array; bytes: Uint8Array; material: OfficeCertificateMaterial }> = []
    for (let index = 0; index < metadata.certificateLengths.length; index++) {
      const der = owner.copy_certificate(index); requireIndependentOutput(der, writer.memory)
      if (der.byteLength !== metadata.certificateLengths[index]) throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', 'PFX 证书长度不匹配。')
      const inspected = await writer.module.inspect_signature_certificates(der, context)
      if (!isSignatureWasmInspection(inspected)) throw new OfficeSignatureError('WASM_API_MISSING', 'PFX 证书缺少解析接口。')
      try {
        const bytes = inspected.copy_material(); requireIndependentOutput(bytes, writer.memory)
        const info = signatureInspectionMetadata(inspected.metadata(), context, bytes)
        account(info.transfer); assembly.copies += info.materialAssembly.copies; assembly.bytes += info.materialAssembly.bytes
        if (info.certificates.length !== 1) throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '单个 PFX 证书解析数量无效。')
        certificates.push({ der, bytes, material: info.certificates[0]! })
      } finally { inspected.free() }
    }
    const challenge = new TextEncoder().encode('Office PKCS12 key and certificate ownership check v1')
    let selected = -1, lastError: unknown
    for (let index = 0; index < certificates.length; index++) {
      const certificate = certificates[index]!
      const key = owner.copy_key(keyIndex)
      try {
        requireIndependentOutput(key, writer.memory)
        if (!key.length || key.length > 256 * 1024) throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', 'PFX 私钥长度无效。')
        const algorithm: OfficeSignatureAlgorithm = { name: certificate.material.info.publicKeyAlgorithm === '1.2.840.10045.2.1' ? 'ECDSA' : 'RSASSA-PKCS1-v1_5',
          uri: '', hash: 'SHA-256', saltLength: null }
        // The public material owner is independent, so appending a challenge
        // cannot invalidate any retained certificate span or WASM view.
        const bytes = new Uint8Array(certificate.bytes.length + challenge.length)
        bytes.set(certificate.bytes); bytes.set(challenge, certificate.bytes.length)
        assembly.copies += 2; assembly.bytes += bytes.length
        const signature = await signOfficeSignatureMaterial(globalThis.crypto.subtle, key, algorithm,
          { certificates: [certificate.material], signedInfo: { byteOffset: certificate.bytes.length, byteLength: challenge.length }, signatureValue: { byteOffset: 0, byteLength: 0 } }, bytes)
        signature.fill(0); selected = index; break
      } catch (error) {
        const expected = error instanceof OfficeSignatureError
          ? ['SIGNATURE_UNSUPPORTED_ALGORITHM', 'SIGNATURE_KEY_MISMATCH', 'SIGNATURE_INVALID_CERTIFICATE'].includes(error.code)
          : error instanceof DOMException && ['DataError', 'OperationError', 'NotSupportedError'].includes(error.name)
        if (!expected) throw error
        lastError = error
      } finally { key.fill(0) }
    }
    if (selected < 0) throw new OfficeSignatureError('SIGNATURE_KEY_MISMATCH', 'PFX 中没有与所选私钥匹配且可签名的证书。', lastError instanceof Error ? lastError.message : undefined)
    const ordered = [certificates[selected]!, ...certificates.filter((_, index) => index !== selected)]
    const text = ordered.map(certificate => `-----BEGIN CERTIFICATE-----\n${officePackageBase64(signatureMaterialBytes(certificate.bytes, certificate.material.der)).match(/.{1,64}/g)!.join('\n')}\n-----END CERTIFICATE-----\n`).join('')
    const encoded = new TextEncoder().encode(text)
    if (encoded.length > 256 * 1024) throw new OfficeSignatureError('SIGNATURE_MEMORY_LIMIT', 'PFX 证书链超过签名输入预算。')
    assembly.copies++; assembly.bytes += encoded.length
    selectedKey = owner.copy_key(keyIndex); requireIndependentOutput(selectedKey, writer.memory)
    account(readBoundaryCopyStats(requireMatchingWasmResult(owner.metadata(), context).transfer))
    result = { privateKey: selectedKey, certificates: encoded }; return result
  } finally {
    if (!result) selectedKey?.fill(0)
    try { owner.free() } catch (error) { selectedKey?.fill(0); throw error }
  }
}
