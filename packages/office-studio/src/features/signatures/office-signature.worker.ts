import { isSignatureWasmArchivePreparation, isSignatureWasmInspection, isSignatureWasmPreparation, isWriterWasmResult, loadWriterWasm } from '../../parser/wasm-modules.ts'
import type { LoadedWasmModule, SignatureWasmInspection, WriterWasmModule, WriterWasmResult } from '../../parser/wasm-modules.ts'
import { isWasmRecord, readBoundaryCopyStats, requireIndependentOutput, requireMatchingWasmResult, requireWasmTaskControl,
  serializeWasmError } from '../../platform/wasm/task-protocol.ts'
import type { BoundaryCopyStats, WasmTaskControl } from '../../platform/wasm/task-protocol.ts'
import { requireTrustedOfficeArchive, signatureInspectionMetadata, signatureMaterialBytes, signaturePreparationMetadata } from './office-signature-material.ts'
import { signOfficeSignatureMaterial, verifyOfficeSignatureReport } from './office-signature-crypto.ts'
import type { LocatedOfficeCertificate } from './office-signature-crypto.ts'
import type { OfficeCertificateMaterial, OfficeSignatureByteSpan, OfficeSignatureEvidenceMetadata, OfficeSignatureMaterial,
  OfficeSignatureOutcome, OfficeSignatureProgress, OfficeSignatureValidationTimestamp } from './office-signature-types.ts'
import { OFFICE_CRL_COUNT_LIMIT, OFFICE_CRL_FILE_LIMIT, OFFICE_OCSP_COUNT_LIMIT, OFFICE_OCSP_RESPONSE_LIMIT, OfficeSignatureError } from './office-signature-types.ts'
import { decodePkcs12SigningIdentity } from './office-signature-pkcs12.ts'
import { readOcspEvidence, readRevocationEvidence, readTimestampEvidence } from './office-signature-evidence.ts'
import type { EvidenceWorkBudget } from './office-signature-evidence.ts'
import { createOfficeRevocationCheck, officeCertificateSerialKey } from './office-signature-revocation.ts'
import type { LocatedRevocationList } from './office-signature-revocation.ts'
import { createOfficeOcspCheck } from './office-signature-ocsp.ts'
import type { LocatedOcspResponse } from './office-signature-ocsp.ts'
import { preferredOfficeTimestamp, verifyOfficeTimestamp } from './office-signature-timestamp.ts'
import type { OfficeTimestampResult } from './office-signature-timestamp.ts'
import { officeTimestampAuthorityUrl, requestOfficeTimestamp } from './office-signature-tsa-request.ts'
import { loadOnlineOfficeOcsp, officeOcspResponderUrl } from './office-signature-online-ocsp.ts'
import { officeArchiveEvidence } from './office-signature-archive-evidence.ts'
import type { CollectOfficeArchiveEvidence } from './office-signature-archive-evidence.ts'
import { officeExternalReferenceBytes } from './office-signature-external-references.ts'

const scope = self as unknown as { onmessage: ((event: MessageEvent<unknown>) => void) | null; postMessage(message: unknown, transfer?: Transferable[]): void }
interface Request {
  type: 'office-signature'
  action: 'inspect' | 'sign' | 'remove' | 'archive'
  context: WasmTaskControl
  moduleUrl: string
  bytes: ArrayBuffer
  trustedCertificates: ArrayBuffer[]
  trustedTimestampCertificates: ArrayBuffer[]
  revocationIssuerCertificates: ArrayBuffer[]
  revocationLists: ArrayBuffer[]
  ocspResponses: ArrayBuffer[]
  externalReferences: Array<{ uri: string; bytes: ArrayBuffer }>
  ocspResponderUrl?: string
  requireRevocation?: boolean
  verificationTime?: string
  certificates?: ArrayBuffer
  privateKey?: CryptoKey | ArrayBuffer
  privateKeyPassword?: ArrayBuffer
  keyFormat?: 'pkcs8' | 'pkcs12'
  pkcs12KeyIndex?: number
  purpose?: string
  setupId?: string
  signatureAlgorithm?: string
  timestampAuthorityUrl?: string
  archivePartName?: string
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
const totalBytes = (buffers: readonly ArrayBuffer[]): number => buffers.reduce((total, buffer) => total + buffer.byteLength, 0)
const selectedSerials = (certificates: readonly OfficeCertificateMaterial[]): string[] =>
  [...new Set(certificates.map(certificate => officeCertificateSerialKey(certificate.info.serialNumber)))]
    .filter(serial => /^(?:[0-9a-f]{2}){1,20}$/.test(serial))

function certificateRevocationCheck(subtle: SubtleCrypto, lists: LocatedRevocationList[], responses: LocatedOcspResponse[],
  problems: string[], checkedAt: number, certificates: LocatedOfficeCertificate[], required: boolean,
  retained: number, loadOnline?: ReturnType<typeof loadOnlineOfficeOcsp>, onlineCurrent = false) {
  if (!lists.length && !responses.length && !problems.length && !required && !loadOnline) return undefined
  const directCrl = createOfficeRevocationCheck(subtle, lists.filter(list => !list.material.info.indirect), [], checkedAt)
  const ocsp = responses.length ? createOfficeOcspCheck(subtle, responses, certificates, checkedAt, directCrl) : undefined
  const online: typeof ocsp = loadOnline ? async (child, issuer, time, evidence) => {
    const result = await loadOnline(child, issuer, retained)
    if (typeof result === 'string') { if (!problems.includes(result)) problems.push(result); return 'unknown' }
    const inspectionTime = onlineCurrent && time === checkedAt ? Math.max(time, result.receivedAt) : time
    return createOfficeOcspCheck(subtle, [result.response], certificates, result.receivedAt, directCrl)(child, issuer, inspectionTime, evidence)
  } : undefined
  return createOfficeRevocationCheck(subtle, lists, problems, checkedAt, certificates, ocsp, online)
}

async function checkTimestampEvidence(writer: LoadedWasmModule<WriterWasmModule>, subtle: SubtleCrypto, signature: OfficeSignatureMaterial,
  bytes: Uint8Array, context: WasmTaskControl, retained: number, verifiedAt: string, roots: LocatedOfficeCertificate[],
  externalLists: readonly Uint8Array[], externalOcsp: LocatedOcspResponse[], revocationIssuers: LocatedOfficeCertificate[],
  requireRevocation: boolean, workBudget: EvidenceWorkBudget,
  account: (value: OfficeSignatureEvidenceMetadata) => void, loadOnline?: ReturnType<typeof loadOnlineOfficeOcsp>,
  collect?: CollectOfficeArchiveEvidence, newArchiveEvidence?: {
    lists: readonly Uint8Array[]
    responses: LocatedOcspResponse[]
    issuers: LocatedOfficeCertificate[]
    online?: ReturnType<typeof loadOnlineOfficeOcsp>
  }) {
  const failure = (error: string): OfficeTimestampResult => ({
    trust: error.startsWith('SIGNATURE_UNSUPPORTED_') || error.startsWith('SIGNATURE_TIMESTAMP_BUDGET') ? 'unsupported' : 'invalid',
    errors: [error],
  })
  const values = signature.timestampValidationValues
  const timestampsExist = signature.timestamps?.length || signature.validationTimestamps?.length
  const tsaCertificateInputs = timestampsExist ? [
    ...(values?.certificates ?? []).map(range => signatureMaterialBytes(bytes, range)),
    ...roots.map(root => signatureMaterialBytes(root.bytes, root.material.der)),
  ].slice(0, 32) : []
  const attachedCrls = timestampsExist ? (values?.revocationLists ?? []).map(range => signatureMaterialBytes(bytes, range)) : []
  const attachedOcsp = await readOcspEvidence(writer,
    timestampsExist ? (values?.ocspResponses ?? []).map(range => signatureMaterialBytes(bytes, range)) : [],
    context, retained, account, workBudget)
  const retainedTimestampSources = retained + attachedOcsp.retainedBytes
  const verify = async (ranges: { token: OfficeSignatureByteSpan; signedXml: OfficeSignatureByteSpan; kind?: 'signature' | OfficeSignatureValidationTimestamp['kind'];
    propertyIndex?: number; detached?: boolean }, newlyArchived = false): Promise<OfficeTimestampResult> => {
    const token = await readTimestampEvidence(writer, signatureMaterialBytes(bytes, ranges.token), signatureMaterialBytes(bytes, ranges.signedXml),
      context, retainedTimestampSources, account, workBudget, ranges.kind === 'archive', tsaCertificateInputs)
    if (typeof token === 'string') return failure(token)
    const embedded: Uint8Array[] = token.material.revocationLists.map(range => signatureMaterialBytes(token.bytes, range))
    const extra = newlyArchived ? newArchiveEvidence : undefined
    const revocationLists = [...externalLists, ...attachedCrls, ...embedded, ...extra?.lists ?? []]
    const supportingCertificates = [...revocationIssuers, ...extra?.issuers ?? [], ...token.material.certificates.map(material => ({ material, bytes: token.bytes }))]
    const revocation = await readRevocationEvidence(writer, revocationLists, context, selectedSerials(supportingCertificates.map(item => item.material)),
      retainedTimestampSources + token.bytes.byteLength, account, workBudget)
    const tokenResponses: Uint8Array[] = token.material.ocspResponses.map(range => signatureMaterialBytes(token.bytes, range))
    const ocsp = await readOcspEvidence(writer, tokenResponses, context, retainedTimestampSources + token.bytes.byteLength + revocation.retainedBytes, account, workBudget)
    const checkRevocation = certificateRevocationCheck(subtle, revocation.lists, [...externalOcsp, ...attachedOcsp.responses, ...ocsp.responses, ...extra?.responses ?? []],
      [...values?.problems ?? [], ...revocation.problems, ...attachedOcsp.problems, ...ocsp.problems],
      Date.parse(verifiedAt) / 1000, supportingCertificates, requireRevocation,
      retainedTimestampSources + token.bytes.byteLength + revocation.retainedBytes + ocsp.retainedBytes, extra?.online ?? loadOnline)
    const result = await verifyOfficeTimestamp(subtle, token, roots, Date.parse(verifiedAt), checkRevocation, requireRevocation, !!collect)
    if (result.evidence && collect && !ranges.detached) {
      if (ranges.propertyIndex === undefined) throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '归档验证结果缺少时间戳属性的位置。')
      const included = new Set(token.material.certificates.slice(0, token.material.embeddedCertificateCount ?? 0)
        .map(certificate => certificate.info.fingerprintSha256))
      for (const certificate of result.evidence.certificates) {
        if (included.has(certificate.material.info.fingerprintSha256)) result.evidence.certificates.delete(certificate)
      }
      for (const list of result.evidence.lists) {
        if (list.source && embedded.includes(list.source)) result.evidence.lists.delete(list)
      }
      for (const response of result.evidence.responses) {
        if (response.source && tokenResponses.includes(response.source)) result.evidence.responses.delete(response)
      }
      collect(result.evidence, ranges.propertyIndex)
    }
    return result
  }
  let signatureTime: OfficeTimestampResult = { trust: 'notVerified', errors: [] }
  let latestSignatureTime = 0
  for (const problem of signature.timestampProblems ?? []) signatureTime = preferredOfficeTimestamp(signatureTime, failure(problem))
  for (const ranges of signature.timestamps ?? []) {
    const result = await verify(ranges)
    signatureTime = preferredOfficeTimestamp(signatureTime, result)
    if (result.trust === 'trusted') latestSignatureTime = Math.max(latestSignatureTime, result.generatedAtMs ?? 0)
  }

  const validationTimes: OfficeSignatureValidationTimestamp[] = []
  const verifiedTimes: number[] = []
  const problems = [...signature.validationTimestampProblems ?? []]
  for (const [index, ranges] of (signature.validationTimestamps ?? []).entries()) {
    const newlyArchived = !!newArchiveEvidence && ranges.kind === 'archive' && ranges === signature.validationTimestamps?.at(-1)
    let result = await verify(ranges, newlyArchived)
    const preceding = ranges.precedingValidationIndexes?.map(index => verifiedTimes[index] ?? 0) ?? verifiedTimes
    const previousTime = ranges.kind === 'archive' ? Math.max(latestSignatureTime, ...preceding) : latestSignatureTime
    if (result.trust === 'trusted' && previousTime && (result.generatedAtMs ?? 0) <= previousTime) {
      result = failure('SIGNATURE_INVALID_XADES_REFERENCE: 时间戳未晚于它覆盖的前序时间戳。')
    }
    verifiedTimes[index] = result.trust === 'trusted' ? result.generatedAtMs ?? 0 : 0
    if (result.trust === 'notVerified') continue
    validationTimes.push({ kind: ranges.kind, trust: result.trust, errors: result.errors,
      ...(result.trust === 'trusted' && result.generatedAtMs !== undefined
        ? { time: new Date(result.generatedAtMs).toISOString(), authority: result.authority } : {}) })
  }
  return { signatureTime, validationTimes, validationProblems: problems }
}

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
    const referenceUris = request.externalReferences.map(reference => reference.uri)
    const referenceBuffers = request.externalReferences.map(reference => reference.bytes)
    const referenceSources = referenceBuffers.map(buffer => new Uint8Array(buffer))
    progress({ stage: 'loading', message: '正在加载 Office 签名读写模块' })
    if (moduleUrl !== undefined && moduleUrl !== request.moduleUrl) throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '同一签名 Worker 不能切换 WASM 模块。')
    moduleUrl = request.moduleUrl
    loading ??= loadWriterWasm(moduleUrl).catch(error => { loading = undefined; throw error })
    const writer = await loading
    const roots: LocatedOfficeCertificate[] = [], timestampRoots: LocatedOfficeCertificate[] = [], revocationIssuers: LocatedOfficeCertificate[] = []
    const rootInput = [
      ...request.trustedCertificates.map(bytes => ({ bytes, target: roots })),
      ...request.trustedTimestampCertificates.map(bytes => ({ bytes, target: timestampRoots })),
      ...request.revocationIssuerCertificates.map(bytes => ({ bytes, target: revocationIssuers })),
    ]
    const certificateBuffers = rootInput.map(item => item.bytes)
    progress({ stage: 'certificates', message: '正在读取配置的证书', completed: 0, total: rootInput.length })
    for (let index = 0; index < rootInput.length; index++) {
      const { bytes, target } = rootInput[index]!
      const owner = await writer.module.inspect_signature_certificates(new Uint8Array(bytes), context)
      if (!isSignatureWasmInspection(owner)) throw new OfficeSignatureError('WASM_API_MISSING', '证书结果缺少所有权接口。')
      try {
        const material = independentMaterial(owner, writer, context), metadata = signatureInspectionMetadata(material.metadata, context, material.bytes)
        account(metadata)
        target.push(...metadata.certificates.map(certificate => ({ material: certificate, bytes: material.bytes })))
        if (target.length > 32) throw new OfficeSignatureError('SIGNATURE_MEMORY_LIMIT', '信任证书数量超过预算。')
      } finally { owner.free() }
      progress({ stage: 'certificates', message: '正在读取配置的证书', completed: index + 1, total: rootInput.length })
    }
    const inspectSignatures = async (bytes: Uint8Array, archive?: { partName: string; collect?: CollectOfficeArchiveEvidence }) => {
      progress({ stage: 'references', message: '正在检查签名引用及未签内容' })
      const owner = await writer.module.inspect_package_signatures_with_references(bytes, context, referenceUris, referenceSources)
      if (!isSignatureWasmInspection(owner)) throw new OfficeSignatureError('WASM_API_MISSING', '签名检查结果缺少所有权接口。')
      let publicMaterial: ReturnType<typeof independentMaterial>, metadata: ReturnType<typeof signatureInspectionMetadata>
      try {
        publicMaterial = independentMaterial(owner, writer, context)
        metadata = signatureInspectionMetadata(publicMaterial.metadata, context, publicMaterial.bytes)
        account(metadata)
      } finally { owner.free() }
      const verifiedAt = request.action === 'sign' || request.action === 'archive' ? new Date().toISOString() : request.verificationTime ?? new Date().toISOString()
      const signatures: OfficeSignatureOutcome['signatures'] = []
      const serials = selectedSerials([...metadata.signatures.flatMap(signature => signature.certificates), ...revocationIssuers.map(issuer => issuer.material)])
      const retained = totalBytes([...new Set([
        request.bytes, bytes.buffer as ArrayBuffer, ...certificateBuffers, ...request.revocationLists, ...request.ocspResponses, ...referenceBuffers,
        publicMaterial.bytes.buffer as ArrayBuffer, ...[...roots, ...timestampRoots, ...revocationIssuers].map(root => root.bytes.buffer as ArrayBuffer),
        ...(request.certificates ? [request.certificates] : []), ...(privateBytes ? [privateBytes.buffer as ArrayBuffer] : []),
        ...(decodedKey ? [decodedKey.buffer as ArrayBuffer] : []), ...(request.privateKeyPassword ? [request.privateKeyPassword] : []),
      ])])
      const workBudget: EvidenceWorkBudget = { remainingBytes: context.budget.maxWorkingBytes, cachedBytes: 0 }
      const loadOnline = request.ocspResponderUrl ? loadOnlineOfficeOcsp(writer, request.ocspResponderUrl, context, workBudget, account, assembly) : undefined
      const externalLists = request.revocationLists.map(buffer => new Uint8Array(buffer))
      const supplied = await readRevocationEvidence(writer, externalLists, context, serials, retained, account, workBudget)
      const suppliedOcsp = await readOcspEvidence(writer, request.ocspResponses.map(buffer => new Uint8Array(buffer)),
        context, retained + supplied.retainedBytes, account, workBudget)
      const retainedInputs = retained + supplied.retainedBytes + suppliedOcsp.retainedBytes
      progress({ stage: 'verifying', message: '正在校验证书公钥、签名值及证书链', completed: 0, total: metadata.reports.length })
      for (let index = 0; index < metadata.reports.length; index++) {
        const partName = metadata.reports[index]!.partName
        const archiveTarget = partName === archive?.partName ? archive : undefined
        const collect = archiveTarget?.collect
        const offline = !!archiveTarget && !collect
        const externalOcsp = offline ? [] : suppliedOcsp.responses
        const externalRevocation = offline ? [] : supplied.lists
        const issuers = offline ? [] : revocationIssuers
        const online = offline ? undefined : loadOnline
        const signature = metadata.signatures[index]!
        const embedded = (signature.revocationLists ?? []).map(range => signatureMaterialBytes(publicMaterial.bytes, range))
        const evidence = await readRevocationEvidence(writer, embedded, context, serials, retainedInputs, account, workBudget)
        const embeddedOcsp = (signature.ocspResponses ?? []).map(range => signatureMaterialBytes(publicMaterial.bytes, range))
        const ocsp = await readOcspEvidence(writer, embeddedOcsp, context, retainedInputs + evidence.retainedBytes, account, workBudget)
        const allResponses = [...externalOcsp, ...ocsp.responses]
        const supportingCertificates = [...issuers, ...signature.certificates.map(material => ({ material, bytes: publicMaterial.bytes }))]
        const evidenceProblems = [...(signature.revocationProblems ?? []), ...evidence.problems, ...ocsp.problems,
          ...(offline ? [] : [...supplied.problems, ...suppliedOcsp.problems])]
        const retainedEvidence = retainedInputs + evidence.retainedBytes + ocsp.retainedBytes
        const checkRevocation = certificateRevocationCheck(subtle, [...externalRevocation, ...evidence.lists], allResponses,
          evidenceProblems, Date.parse(verifiedAt) / 1000, supportingCertificates, !!request.requireRevocation,
          retainedEvidence, online, request.action === 'sign' || request.action === 'archive' || request.verificationTime === undefined)
        const timestamp = await checkTimestampEvidence(writer, subtle, signature, publicMaterial.bytes, context,
          retainedEvidence, verifiedAt, timestampRoots,
          offline ? embedded : [...externalLists, ...embedded], allResponses, supportingCertificates, !!request.requireRevocation, workBudget, account, online, collect,
          offline ? { lists: externalLists, responses: suppliedOcsp.responses, issuers: revocationIssuers, online: loadOnline } : undefined)
        const report = await verifyOfficeSignatureReport(subtle, metadata.reports[index]!, signature, publicMaterial.bytes, roots, verifiedAt,
          checkRevocation, request.requireRevocation, timestamp.signatureTime, collect)
        if (timestamp.validationTimes.length) report.validationTimestamps = timestamp.validationTimes
        report.errors = [...new Set([...report.errors, ...timestamp.validationProblems, ...timestamp.validationTimes.flatMap(stamp => stamp.errors)])]
        if (collect && (timestamp.validationProblems.length
          || timestamp.validationTimes.some(stamp => stamp.trust !== 'trusted'))) {
          throw new OfficeSignatureError('SIGNATURE_ARCHIVE_PREREQUISITE', '所选签名的已有长期验证时间戳未通过验证。')
        }
        signatures.push(report)
        progress({ stage: 'verifying', message: '正在校验证书公钥、签名值及证书链', completed: index + 1, total: metadata.reports.length })
      }
      return signatures
    }
    let bytes: Uint8Array = new Uint8Array(request.bytes), createdPartName: string | undefined
    let archiveBaseline: OfficeSignatureOutcome['signatures'] | undefined, archivedPartName: string | undefined
    if (request.action === 'sign') {
      if (!request.privateKey || request.keyFormat !== 'pkcs12' && !request.certificates) throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '缺少证书或签名私钥。')
      let certificates: Uint8Array | undefined = request.certificates ? new Uint8Array(request.certificates) : undefined
      const retainedBytes = bytes.byteLength + totalBytes(certificateBuffers) + totalBytes(request.revocationLists)
        + totalBytes(request.ocspResponses) + totalBytes(referenceBuffers)
        + totalBytes([...new Set([...roots, ...timestampRoots, ...revocationIssuers].map(value => value.bytes.buffer as ArrayBuffer))]) + (certificates?.byteLength ?? 0)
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
        { signingTime: new Date().toISOString(), purpose: request.purpose ?? '', setupId: request.setupId ?? '',
          signatureAlgorithm: request.signatureAlgorithm, timestamped: !!request.timestampAuthorityUrl })
      if (!isSignatureWasmPreparation(owner)) throw new OfficeSignatureError('WASM_API_MISSING', '签名准备结果缺少所有权接口。')
      try {
        const material = independentMaterial(owner, writer, context), metadata = signaturePreparationMetadata(material.metadata, context, material.bytes)
        assembly.copies += metadata.materialAssembly.copies; assembly.bytes += metadata.materialAssembly.bytes
        createdPartName = metadata.signaturePart
        progress({ stage: 'signing', message: '正在使用所选证书私钥签署' })
        const value = await signOfficeSignatureMaterial(subtle, decodedKey ?? request.privateKey as CryptoKey,
          metadata.signatureAlgorithm, metadata.signingMaterial, material.bytes)
        try {
          let response: Uint8Array | undefined
          if (request.timestampAuthorityUrl) {
            progress({ stage: 'signing', message: '正在请求可信时间戳' })
            const nonce = crypto.getRandomValues(new Uint8Array(16))
            const query = new Uint8Array(requireIndependentOutput(owner.create_timestamp_request(value, nonce), writer.memory))
            if (!query.byteLength || query.byteLength > 1024) throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '时间戳请求大小无效。')
            const budget = Math.min(context.budget.maxInputBytes, Math.floor((context.budget.maxWorkingBytes - retainedBytes - material.bytes.byteLength) / 4))
            if (budget <= 0) throw new OfficeSignatureError('SIGNATURE_TIMESTAMP_BUDGET', '时间戳回执没有可用的内存预算。')
            const reply = await requestOfficeTimestamp(request.timestampAuthorityUrl, query, budget)
            response = reply.bytes; assembly.copies += reply.copies; assembly.bytes += response.byteLength
          }
          progress({ stage: 'writing', message: '正在写入 Office 原生签名关系' })
          const result = response ? owner.finish_timestamped_signature(response) : owner.finish_signature(value)
          try { const output = exportedBytes(result, writer, context); aggregateBoundary(boundary, output.boundary); bytes = output.bytes }
          finally { result.free() }
        } finally { value.fill(0) }
      } finally { owner.free() }
    } else if (request.action === 'archive') {
      const partName = request.archivePartName!
      const evidence = officeArchiveEvidence()
      archiveBaseline = await inspectSignatures(bytes, { partName, collect: evidence.collect })
      const target = archiveBaseline.find(signature => signature.partName === partName)
      if (!target?.integrityValid || !target.coverageComplete || target.cryptographicValid !== true
        || target.timestampTrust !== 'trusted' || target.revocation === 'revoked' || request.requireRevocation && target.revocation !== 'good') {
        throw new OfficeSignatureError('SIGNATURE_ARCHIVE_PREREQUISITE', '归档要求签名完整、吊销状态符合设置，并含有可信的签名时间戳。')
      }
      const retained = totalBytes([...new Set([request.bytes, ...certificateBuffers, ...request.revocationLists, ...request.ocspResponses, ...referenceBuffers,
        ...evidence.sources.map(source => source.buffer as ArrayBuffer),
        ...[...roots, ...timestampRoots, ...revocationIssuers].map(item => item.bytes.buffer as ArrayBuffer)])])
      const maxWorkingBytes = context.budget.maxWorkingBytes - retained
      if (maxWorkingBytes <= 0) throw new OfficeSignatureError('SIGNATURE_MEMORY_LIMIT', '归档没有可用的工作内存预算。')
      const archiveContext = { ...context, budget: { ...context.budget, maxWorkingBytes } }
      progress({ stage: 'references', message: '正在计算归档时间戳摘要' })
      const nonce = crypto.getRandomValues(new Uint8Array(16))
      const owner = await writer.module.prepare_package_archive_timestamp_with_references(bytes, nonce, archiveContext,
        { partName, evidence: evidence.descriptors }, evidence.sources, referenceUris, referenceSources)
      if (!isSignatureWasmArchivePreparation(owner)) throw new OfficeSignatureError('WASM_API_MISSING', '归档准备结果缺少所有权接口。')
      try {
        const query = new Uint8Array(requireIndependentOutput(owner.copy_request(), writer.memory))
        const retainedBytes = owner.retained_bytes()
        if (!query.byteLength || query.byteLength > 1024 || !Number.isSafeInteger(retainedBytes) || retainedBytes < bytes.byteLength) {
          throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '归档请求长度或内存计量无效。')
        }
        const replyBudget = Math.min(context.budget.maxInputBytes, Math.floor((maxWorkingBytes - retainedBytes - query.byteLength) / 4))
        if (replyBudget <= 0) throw new OfficeSignatureError('SIGNATURE_TIMESTAMP_BUDGET', '归档回执没有可用的内存预算。')
        progress({ stage: 'signing', message: '正在请求归档时间戳' })
        const reply = await requestOfficeTimestamp(request.timestampAuthorityUrl!, query, replyBudget)
        assembly.copies += reply.copies; assembly.bytes += reply.bytes.byteLength
        progress({ stage: 'writing', message: '正在写入归档时间戳' })
        const result = owner.finish_archive_timestamp(reply.bytes)
        try { const output = exportedBytes(result, writer, archiveContext); aggregateBoundary(boundary, output.boundary); bytes = output.bytes }
        finally { result.free() }
        archivedPartName = partName
      } finally { owner.free() }
    } else if (request.action === 'remove') {
      progress({ stage: 'writing', message: '正在移除所选 Office 原生签名' })
      const owner = await writer.module.remove_package_signatures(bytes, context, { partNames: request.partNames ?? null })
      try { const output = exportedBytes(owner, writer, context); aggregateBoundary(boundary, output.boundary); bytes = output.bytes }
      finally { owner.free() }
    }
    const signatures = await inspectSignatures(bytes, archivedPartName ? { partName: archivedPartName } : undefined)
    if (archiveBaseline && archivedPartName) {
      requireTrustedOfficeArchive({ signatures, archivedPartName }, archivedPartName)
      const before = archiveBaseline.find(signature => signature.partName === archivedPartName)!
      const after = signatures.find(signature => signature.partName === archivedPartName)!
      const previousStamps = before.validationTimestamps ?? []
      const currentStamps = after.validationTimestamps ?? []
      if (after.revocation === 'revoked' || (request.requireRevocation || before.revocation === 'good') && after.revocation !== 'good'
        || currentStamps.length !== previousStamps.length + 1
        || previousStamps.some((stamp, index) => {
          const current = currentStamps[index]
          return current?.kind !== stamp.kind || current.trust !== stamp.trust || current.time !== stamp.time || current.authority !== stamp.authority
        })
        || signatures.length !== archiveBaseline.length
        || archiveBaseline.some(previous => !signatures.some(current => current.partName === previous.partName
          && current.signatureId === previous.signatureId && current.integrityValid === previous.integrityValid
          && current.coverageComplete === previous.coverageComplete && current.cryptographicValid === previous.cryptographicValid
          && current.timestampTrust === previous.timestampTrust && current.trustedTimestamp === previous.trustedTimestamp))) {
        throw new OfficeSignatureError('SIGNATURE_VERIFICATION_FAILED', '归档结果改变了既有签名或时间戳，未发布文件。')
      }
    }
    if (createdPartName) {
      const created = signatures.find(signature => signature.partName === createdPartName)
      if (!created || !created.integrityValid || !created.coverageComplete || created.cryptographicValid !== true
        || created.revocation === 'revoked' || request.requireRevocation && created.revocation !== 'good'
        || request.timestampAuthorityUrl && created.timestampTrust !== 'trusted') {
        throw new OfficeSignatureError('SIGNATURE_VERIFICATION_FAILED', '新签名没有通过原生引用和公钥校验。')
      }
    }
    const packageSha256 = hex(new Uint8Array(await subtle.digest('SHA-256', new Uint8Array(bytes.buffer as ArrayBuffer, bytes.byteOffset, bytes.byteLength))))
    const inputTransfers = 1 + rootInput.length + request.revocationLists.length + request.ocspResponses.length + referenceBuffers.length
      + Number(!!request.certificates) + Number(!!privateBytes) + Number(!!request.privateKeyPassword)
    const inputBytes = request.bytes.byteLength + totalBytes(certificateBuffers) + totalBytes(request.revocationLists)
      + totalBytes(request.ocspResponses) + totalBytes(referenceBuffers)
      + (request.certificates?.byteLength ?? 0) + (privateBytes?.byteLength ?? 0) + password.byteLength
    const output = request.action === 'inspect' ? undefined : bytes
    const outcome: OfficeSignatureOutcome = { context, signatures, packageSha256, bytes: output, createdPartName, archivedPartName,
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
    const referenceBytes = officeExternalReferenceBytes(data.externalReferences, 'buffer')
    if (!['inspect', 'sign', 'remove', 'archive'].includes(String(data.action)) || !(data.bytes instanceof ArrayBuffer)
      || !data.bytes.byteLength || typeof data.moduleUrl !== 'string' || !data.moduleUrl.trim()
      || !Array.isArray(data.trustedCertificates) || data.trustedCertificates.length > 32
      || !data.trustedCertificates.every(certificate => certificate instanceof ArrayBuffer && certificate.byteLength > 0 && certificate.byteLength <= 256 * 1024)
      || !Array.isArray(data.trustedTimestampCertificates) || data.trustedTimestampCertificates.length > 32
      || !data.trustedTimestampCertificates.every(certificate => certificate instanceof ArrayBuffer && certificate.byteLength > 0 && certificate.byteLength <= 256 * 1024)
      || !Array.isArray(data.revocationIssuerCertificates) || data.revocationIssuerCertificates.length > 32
      || !data.revocationIssuerCertificates.every(certificate => certificate instanceof ArrayBuffer && certificate.byteLength > 0 && certificate.byteLength <= 256 * 1024)
      || !Array.isArray(data.revocationLists) || data.revocationLists.length > OFFICE_CRL_COUNT_LIMIT
      || !data.revocationLists.every(list => list instanceof ArrayBuffer && list.byteLength > 0 && list.byteLength <= OFFICE_CRL_FILE_LIMIT)
      || !Array.isArray(data.ocspResponses) || data.ocspResponses.length > OFFICE_OCSP_COUNT_LIMIT
      || !data.ocspResponses.every(response => response instanceof ArrayBuffer && response.byteLength > 0 && response.byteLength <= OFFICE_OCSP_RESPONSE_LIMIT)
      || data.ocspResponderUrl !== undefined && (typeof data.ocspResponderUrl !== 'string' || officeOcspResponderUrl(data.ocspResponderUrl) !== data.ocspResponderUrl)
      || data.requireRevocation !== undefined && typeof data.requireRevocation !== 'boolean'
      || data.timestampAuthorityUrl !== undefined && (data.action !== 'sign' && data.action !== 'archive' || typeof data.timestampAuthorityUrl !== 'string'
        || data.trustedTimestampCertificates.length === 0 || officeTimestampAuthorityUrl(data.timestampAuthorityUrl) !== data.timestampAuthorityUrl)
      || (data.action === 'archive' ? typeof data.archivePartName !== 'string' || !data.archivePartName || data.archivePartName.length > 4096
        || typeof data.timestampAuthorityUrl !== 'string' || data.partNames !== undefined
        || ['certificates', 'privateKey', 'privateKeyPassword', 'keyFormat', 'pkcs12KeyIndex', 'purpose', 'setupId', 'signatureAlgorithm']
          .some(key => data[key] !== undefined) : data.archivePartName !== undefined)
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
      + data.trustedTimestampCertificates.reduce((total: number, certificate: ArrayBuffer) => total + certificate.byteLength, 0)
      + data.revocationIssuerCertificates.reduce((total: number, certificate: ArrayBuffer) => total + certificate.byteLength, 0)
      + data.revocationLists.reduce((total: number, list: ArrayBuffer) => total + list.byteLength, 0)
      + data.ocspResponses.reduce((total: number, response: ArrayBuffer) => total + response.byteLength, 0) + referenceBytes
      + (data.certificates instanceof ArrayBuffer ? data.certificates.byteLength : 0) + (data.privateKey instanceof ArrayBuffer ? data.privateKey.byteLength : 0)
      + (data.privateKeyPassword instanceof ArrayBuffer ? data.privateKeyPassword.byteLength : 0)
    if (inputBytes > context.budget.maxInputBytes || inputBytes * 2 > context.budget.maxWorkingBytes) {
      throw new OfficeSignatureError('SIGNATURE_MEMORY_LIMIT', '签名文件及证书输入超过内存预算。')
    }
    void run({ ...data, externalReferences: data.externalReferences ?? [] } as unknown as Request)
  } catch (error) {
    if (isWasmRecord(data) && data.privateKey instanceof ArrayBuffer) new Uint8Array(data.privateKey).fill(0)
    if (isWasmRecord(data) && data.privateKeyPassword instanceof ArrayBuffer) new Uint8Array(data.privateKeyPassword).fill(0)
    scope.postMessage({ type: context ? 'error' : 'protocol-error', context,
      error: serializeWasmError(error, { code: 'SIGNATURE_FAILED', message: '签名请求无效。' }) })
  }
}
