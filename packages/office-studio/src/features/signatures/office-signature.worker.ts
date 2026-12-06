import { isSignatureWasmInspection, isSignatureWasmPreparation, isWriterWasmResult, loadWriterWasm } from '../../parser/wasm-modules.ts'
import type { LoadedWasmModule, SignatureWasmInspection, WriterWasmModule, WriterWasmResult } from '../../parser/wasm-modules.ts'
import { isWasmRecord, readBoundaryCopyStats, requireIndependentOutput, requireMatchingWasmResult, requireWasmTaskControl,
  serializeWasmError } from '../../platform/wasm/task-protocol.ts'
import type { BoundaryCopyStats, WasmTaskControl } from '../../platform/wasm/task-protocol.ts'
import { signatureInspectionMetadata, signaturePreparationMetadata } from './office-signature-material.ts'
import { signOfficeSignatureMaterial, verifyOfficeSignatureReport } from './office-signature-crypto.ts'
import type { LocatedOfficeCertificate } from './office-signature-crypto.ts'
import type { OfficeSignatureOutcome, OfficeSignatureProgress } from './office-signature-types.ts'
import { OfficeSignatureError } from './office-signature-types.ts'
import { decodePkcs12SigningIdentity } from './office-signature-pkcs12.ts'

const scope = self as unknown as { onmessage: ((event: MessageEvent<unknown>) => void) | null; postMessage(message: unknown, transfer?: Transferable[]): void }
interface Request {
  type: 'office-signature'
  action: 'inspect' | 'sign' | 'remove'
  context: WasmTaskControl
  moduleUrl: string
  bytes: ArrayBuffer
  trustedCertificates: ArrayBuffer[]
  verificationTime?: string
  certificates?: ArrayBuffer
  privateKey?: CryptoKey | ArrayBuffer
  privateKeyPassword?: ArrayBuffer
  keyFormat?: 'pkcs8' | 'pkcs12'
  pkcs12KeyIndex?: number
  purpose?: string
  setupId?: string
  signatureAlgorithm?: string
  partNames?: string[]
}
let loading: ReturnType<typeof loadWriterWasm> | undefined, moduleUrl: string | undefined, active: WasmTaskControl | undefined
const emptyBoundary = (): BoundaryCopyStats => ({ inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0,
  rustBufferClones: 0, controlDtoConversions: 0, jsonConversions: 0 })
const aggregateBoundary = (target: BoundaryCopyStats, value: BoundaryCopyStats) => {
  for (const key of Object.keys(target) as Array<keyof BoundaryCopyStats>) target[key] += value[key]
}
function independentMaterial(owner: SignatureWasmInspection, writer: LoadedWasmModule<WriterWasmModule>, context: WasmTaskControl) {
  const bytes = owner.copy_material()
  requireIndependentOutput(bytes, writer.memory)
  return { bytes, metadata: owner.metadata(), context }
}
function exportedBytes(owner: WriterWasmResult, writer: LoadedWasmModule<WriterWasmModule>, context: WasmTaskControl) {
  if (!isWriterWasmResult(owner)) throw new OfficeSignatureError('WASM_API_MISSING', '签名写出结果缺少所有权接口。')
  const bytes = owner.copy_bytes()
  requireIndependentOutput(bytes, writer.memory)
  const metadata = requireMatchingWasmResult(owner.metadata(), context)
  if (metadata.byteLength !== bytes.byteLength || !bytes.byteLength || bytes.byteLength > context.budget.maxOutputBytes) {
    throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名写出长度或来源不匹配。')
  }
  return { bytes, boundary: readBoundaryCopyStats(metadata.transfer) }
}
const hex = (bytes: Uint8Array) => Array.from(bytes, byte => byte.toString(16).padStart(2, '0')).join('')

async function run(request: Request): Promise<void> {
  const context = request.context
  const privateBytes = request.privateKey instanceof ArrayBuffer ? new Uint8Array(request.privateKey) : undefined
  const password = request.privateKeyPassword ? new Uint8Array(request.privateKeyPassword) : new Uint8Array()
  let decodedKey: Uint8Array | undefined
  if (active) {
    privateBytes?.fill(0)
    password.fill(0)
    scope.postMessage({ type: 'error', context, error: { code: 'SIGNATURE_BUSY', message: '签名 Worker 正在处理其他任务。' } }); return
  }
  active = context
  const started = performance.now(), boundary = emptyBoundary(), assembly = { copies: 0, bytes: 0 }
  const progress = (value: OfficeSignatureProgress) => scope.postMessage({ type: 'progress', context, progress: value })
  const account = (value: { transfer: BoundaryCopyStats; materialAssembly: { copies: number; bytes: number } }) => {
    aggregateBoundary(boundary, value.transfer); assembly.copies += value.materialAssembly.copies; assembly.bytes += value.materialAssembly.bytes
  }
  try {
    if (!globalThis.crypto?.subtle) throw new OfficeSignatureError('SIGNATURE_PLATFORM_UNAVAILABLE', '此环境没有可用的 WebCrypto 签名能力。')
    const subtle = globalThis.crypto.subtle
    progress({ stage: 'loading', message: '正在加载 Office 签名读写模块' })
    if (moduleUrl !== undefined && moduleUrl !== request.moduleUrl) throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '同一签名 Worker 不能切换 WASM 模块。')
    moduleUrl = request.moduleUrl
    loading ??= loadWriterWasm(moduleUrl).catch(error => { loading = undefined; throw error })
    const writer = await loading
    const roots: LocatedOfficeCertificate[] = []
    progress({ stage: 'certificates', message: '正在读取配置的信任证书', completed: 0, total: request.trustedCertificates.length })
    for (let index = 0; index < request.trustedCertificates.length; index++) {
      const owner = await writer.module.inspect_signature_certificates(new Uint8Array(request.trustedCertificates[index]!), context)
      if (!isSignatureWasmInspection(owner)) throw new OfficeSignatureError('WASM_API_MISSING', '证书结果缺少所有权接口。')
      try {
        const material = independentMaterial(owner, writer, context), metadata = signatureInspectionMetadata(material.metadata, context, material.bytes)
        account(metadata)
        roots.push(...metadata.certificates.map(certificate => ({ material: certificate, bytes: material.bytes })))
        if (roots.length > 32) throw new OfficeSignatureError('SIGNATURE_MEMORY_LIMIT', '信任证书数量超过预算。')
      } finally { owner.free() }
      progress({ stage: 'certificates', message: '正在读取配置的信任证书', completed: index + 1, total: request.trustedCertificates.length })
    }
    let bytes = new Uint8Array(request.bytes), createdPartName: string | undefined
    if (request.action === 'sign') {
      if (!request.privateKey || request.keyFormat !== 'pkcs12' && !request.certificates) throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '缺少证书或签名私钥。')
      let certificates = request.certificates ? new Uint8Array(request.certificates) : undefined
      const retainedBytes = bytes.byteLength + request.trustedCertificates.reduce((total, value) => total + value.byteLength, 0)
        + roots.reduce((total, value) => total + value.bytes.byteLength, 0) + (certificates?.byteLength ?? 0)
      const keyContext = { ...context, budget: { ...context.budget, maxWorkingBytes: context.budget.maxWorkingBytes - retainedBytes } }
      if (keyContext.budget.maxWorkingBytes <= 0) throw new OfficeSignatureError('SIGNATURE_MEMORY_LIMIT', '签名密钥没有可用的工作内存预算。')
      if (privateBytes && request.keyFormat === 'pkcs12') {
        progress({ stage: 'certificates', message: '正在读取 PFX 私钥和证书链' })
        const identity = await decodePkcs12SigningIdentity(writer, privateBytes, password, request.pkcs12KeyIndex ?? 0, keyContext,
          value => aggregateBoundary(boundary, value), assembly)
        decodedKey = identity.privateKey; certificates = identity.certificates
        privateBytes.fill(0); password.fill(0)
      } else if (privateBytes) {
        progress({ stage: 'certificates', message: '正在解码所选签名私钥' })
        const keyOwner = await writer.module.decode_signature_private_key(privateBytes, password, keyContext)
        if (!keyOwner || typeof keyOwner.copy_key !== 'function' || typeof keyOwner.free !== 'function' || typeof keyOwner.metadata !== 'function') throw new OfficeSignatureError('WASM_API_MISSING', '私钥解码结果缺少所有权接口。')
        try {
          decodedKey = keyOwner.copy_key(); requireIndependentOutput(decodedKey, writer.memory)
          const info = requireMatchingWasmResult(keyOwner.metadata(), keyContext)
          if (info.byteLength !== decodedKey.byteLength || !decodedKey.byteLength || decodedKey.byteLength > 256 * 1024) throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '私钥输出长度无效。')
          aggregateBoundary(boundary, readBoundaryCopyStats(info.transfer))
        } finally { keyOwner.free(); privateBytes.fill(0); password.fill(0) }
      }
      progress({ stage: 'references', message: '正在计算 Office 内容和关系摘要' })
      const owner = await writer.module.prepare_package_signature(bytes, certificates!, context,
        { signingTime: new Date().toISOString(), purpose: request.purpose ?? '', setupId: request.setupId ?? '', signatureAlgorithm: request.signatureAlgorithm })
      if (!isSignatureWasmPreparation(owner)) throw new OfficeSignatureError('WASM_API_MISSING', '签名准备结果缺少所有权接口。')
      try {
        const material = independentMaterial(owner, writer, context), metadata = signaturePreparationMetadata(material.metadata, context, material.bytes)
        assembly.copies += metadata.materialAssembly.copies; assembly.bytes += metadata.materialAssembly.bytes
        createdPartName = metadata.signaturePart
        progress({ stage: 'signing', message: '正在使用所选证书私钥签署' })
        const value = await signOfficeSignatureMaterial(subtle, decodedKey ?? request.privateKey as CryptoKey,
          metadata.signatureAlgorithm, metadata.signingMaterial, material.bytes)
        progress({ stage: 'writing', message: '正在写入 Office 原生签名关系' })
        const result = owner.finish_signature(value)
        try { const output = exportedBytes(result, writer, context); aggregateBoundary(boundary, output.boundary); bytes = output.bytes }
        finally { result.free(); value.fill(0) }
      } finally { owner.free() }
    } else if (request.action === 'remove') {
      progress({ stage: 'writing', message: '正在移除所选 Office 原生签名' })
      const owner = await writer.module.remove_package_signatures(bytes, context, { partNames: request.partNames ?? null })
      try { const output = exportedBytes(owner, writer, context); aggregateBoundary(boundary, output.boundary); bytes = output.bytes }
      finally { owner.free() }
    }
    progress({ stage: 'references', message: '正在检查签名引用及未签内容' })
    const owner = await writer.module.inspect_package_signatures(bytes, context)
    if (!isSignatureWasmInspection(owner)) throw new OfficeSignatureError('WASM_API_MISSING', '签名检查结果缺少所有权接口。')
    let publicMaterial: ReturnType<typeof independentMaterial>, metadata: ReturnType<typeof signatureInspectionMetadata>
    try {
      publicMaterial = independentMaterial(owner, writer, context)
      metadata = signatureInspectionMetadata(publicMaterial.metadata, context, publicMaterial.bytes)
      account(metadata)
    } finally { owner.free() }
    const verifiedAt = request.verificationTime ?? new Date().toISOString()
    const signatures: OfficeSignatureOutcome['signatures'] = []
    progress({ stage: 'verifying', message: '正在校验证书公钥、签名值及证书链', completed: 0, total: metadata.reports.length })
    for (let index = 0; index < metadata.reports.length; index++) {
      signatures.push(await verifyOfficeSignatureReport(subtle, metadata.reports[index]!, metadata.signatures[index]!, publicMaterial.bytes, roots, verifiedAt))
      progress({ stage: 'verifying', message: '正在校验证书公钥、签名值及证书链', completed: index + 1, total: metadata.reports.length })
    }
    if (createdPartName) {
      const created = signatures.find(signature => signature.partName === createdPartName)
      if (!created || !created.integrityValid || !created.coverageComplete || created.cryptographicValid !== true) {
        throw new OfficeSignatureError('SIGNATURE_VERIFICATION_FAILED', '新签名没有通过原生引用和公钥校验。')
      }
    }
    const packageSha256 = hex(new Uint8Array(await subtle.digest('SHA-256', new Uint8Array(bytes.buffer as ArrayBuffer, bytes.byteOffset, bytes.byteLength))))
    const inputTransfers = 1 + request.trustedCertificates.length + Number(!!request.certificates) + Number(!!privateBytes) + Number(!!request.privateKeyPassword)
    const inputBytes = request.bytes.byteLength + request.trustedCertificates.reduce((total, certificate) => total + certificate.byteLength, 0)
      + (request.certificates?.byteLength ?? 0) + (privateBytes?.byteLength ?? 0) + password.byteLength
    const output = request.action === 'inspect' ? undefined : bytes
    const outcome: OfficeSignatureOutcome = { context, signatures, packageSha256, bytes: output, createdPartName,
      materialAssembly: assembly, metrics: { elapsedMs: performance.now() - started, boundary,
        transport: { inputTransfers, inputBytes, outputTransfers: output ? 1 : 0, outputBytes: output?.byteLength ?? 0, structuredResultMessages: 1 } } }
    scope.postMessage({ type: 'success', context, outcome }, output ? [output.buffer as ArrayBuffer] : [])
  } catch (error) {
    scope.postMessage({ type: 'error', context, error: serializeWasmError(error, { code: 'SIGNATURE_FAILED', message: 'Office 证书签名操作失败。' }) })
  } finally { privateBytes?.fill(0); decodedKey?.fill(0); password.fill(0); active = undefined }
}

scope.onmessage = ({ data }) => {
  let context: WasmTaskControl | undefined
  try {
    if (!isWasmRecord(data) || data.type !== 'office-signature') throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名请求必须使用统一任务协议。')
    context = requireWasmTaskControl(data.context, 'officeSignature')
    if (!['inspect', 'sign', 'remove'].includes(String(data.action)) || !(data.bytes instanceof ArrayBuffer)
      || !data.bytes.byteLength || typeof data.moduleUrl !== 'string' || !data.moduleUrl.trim()
      || !Array.isArray(data.trustedCertificates) || data.trustedCertificates.length > 32
      || !data.trustedCertificates.every(certificate => certificate instanceof ArrayBuffer && certificate.byteLength > 0 && certificate.byteLength <= 256 * 1024)
      || data.verificationTime !== undefined && (typeof data.verificationTime !== 'string' || !Number.isFinite(Date.parse(data.verificationTime)))
      || data.privateKeyPassword !== undefined && (!(data.privateKeyPassword instanceof ArrayBuffer) || data.privateKeyPassword.byteLength > 4096)
      || data.keyFormat !== undefined && !['pkcs8', 'pkcs12'].includes(String(data.keyFormat))
      || data.pkcs12KeyIndex !== undefined && (data.keyFormat !== 'pkcs12' || !Number.isSafeInteger(data.pkcs12KeyIndex) || Number(data.pkcs12KeyIndex) < 0 || Number(data.pkcs12KeyIndex) >= 16)
      || data.partNames !== undefined && (!Array.isArray(data.partNames) || data.partNames.length > 32
        || !data.partNames.every(name => typeof name === 'string' && name.length <= 4096))
      || data.action === 'sign' && (data.keyFormat === 'pkcs12' ? data.certificates !== undefined || !(data.privateKey instanceof ArrayBuffer) : !(data.certificates instanceof ArrayBuffer) || !data.certificates.byteLength || data.certificates.byteLength > 256 * 1024)
      || data.action === 'sign' && (
        !(data.privateKey instanceof ArrayBuffer || typeof CryptoKey !== 'undefined' && data.privateKey instanceof CryptoKey)
        || data.privateKey instanceof ArrayBuffer && (!data.privateKey.byteLength || data.privateKey.byteLength > (data.keyFormat === 'pkcs12' ? 1024 * 1024 : 256 * 1024)))
      || ['purpose', 'setupId', 'signatureAlgorithm'].some(key => data[key] !== undefined && (typeof data[key] !== 'string' || data[key].length > 4096))) {
      throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '签名请求的文件、证书、私钥或选项无效。')
    }
    const inputBytes = data.bytes.byteLength + data.trustedCertificates.reduce((total: number, certificate: ArrayBuffer) => total + certificate.byteLength, 0)
      + (data.certificates instanceof ArrayBuffer ? data.certificates.byteLength : 0) + (data.privateKey instanceof ArrayBuffer ? data.privateKey.byteLength : 0)
      + (data.privateKeyPassword instanceof ArrayBuffer ? data.privateKeyPassword.byteLength : 0)
    if (inputBytes > context.budget.maxInputBytes || inputBytes * 2 > context.budget.maxWorkingBytes) {
      throw new OfficeSignatureError('SIGNATURE_MEMORY_LIMIT', '签名文件及证书输入超过内存预算。')
    }
    void run(data as unknown as Request)
  } catch (error) {
    if (isWasmRecord(data) && data.privateKey instanceof ArrayBuffer) new Uint8Array(data.privateKey).fill(0)
    if (isWasmRecord(data) && data.privateKeyPassword instanceof ArrayBuffer) new Uint8Array(data.privateKeyPassword).fill(0)
    scope.postMessage({ type: context ? 'error' : 'protocol-error', context,
      error: serializeWasmError(error, { code: 'SIGNATURE_FAILED', message: '签名请求无效。' }) })
  }
}
