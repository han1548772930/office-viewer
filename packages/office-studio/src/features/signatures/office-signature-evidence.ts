import { isSignatureWasmInspection } from '../../parser/wasm-modules.ts'
import type { LoadedWasmModule, WriterWasmModule } from '../../parser/wasm-modules.ts'
import { requireIndependentOutput } from '../../platform/wasm/task-protocol.ts'
import type { WasmTaskControl } from '../../platform/wasm/task-protocol.ts'
import { signatureCrlMetadata, signatureOcspMetadata, signatureTimestampMetadata } from './office-signature-material.ts'
import type { LocatedRevocationList } from './office-signature-revocation.ts'
import type { LocatedOcspResponse } from './office-signature-ocsp.ts'
import type { OfficeSignatureEvidenceMetadata, OfficeTimestampMaterial } from './office-signature-types.ts'
import { OfficeSignatureError } from './office-signature-types.ts'

export interface RevocationEvidence {
  lists: LocatedRevocationList[]
  problems: string[]
  retainedBytes: number
}
export interface LocatedOfficeTimestamp { material: OfficeTimestampMaterial; bytes: Uint8Array }
export interface EvidenceWorkBudget { remainingBytes: number; cachedBytes: number }
export interface OcspEvidence {
  responses: LocatedOcspResponse[]
  problems: string[]
  retainedBytes: number
}

function claimEvidenceBytes(budget: EvidenceWorkBudget, bytes: number): boolean {
  if (bytes > budget.remainingBytes) return false
  budget.remainingBytes -= bytes
  return true
}

export async function readRevocationEvidence(writer: LoadedWasmModule<WriterWasmModule>, inputs: readonly Uint8Array[],
  context: WasmTaskControl, serials: readonly string[], retained: number,
  account: (metadata: OfficeSignatureEvidenceMetadata) => void, workBudget: EvidenceWorkBudget): Promise<RevocationEvidence> {
  const result: RevocationEvidence = { lists: [], problems: [], retainedBytes: 0 }
  for (const input of inputs) {
    const maxWorkingBytes = context.budget.maxWorkingBytes - retained - workBudget.cachedBytes - result.retainedBytes
    if (maxWorkingBytes < input.byteLength * 2 || input.byteLength > context.budget.maxInputBytes || !claimEvidenceBytes(workBudget, input.byteLength)) {
      result.problems.push('SIGNATURE_CRL_BUDGET: 证书吊销列表超过工作内存预算。')
      continue
    }
    const evidenceContext = { ...context, budget: { ...context.budget, maxWorkingBytes } }
    const owner = await writer.module.inspect_signature_crl(input, evidenceContext, serials)
    if (!isSignatureWasmInspection(owner)) throw new OfficeSignatureError('WASM_API_MISSING', '吊销列表结果缺少所有权接口。')
    try {
      const bytes = owner.copy_material()
      requireIndependentOutput(bytes, writer.memory)
      const metadata = signatureCrlMetadata(owner.metadata(), evidenceContext, bytes)
      account(metadata)
      if (metadata.revocationList) {
        result.lists.push({ material: metadata.revocationList, bytes, source: input })
        result.retainedBytes += bytes.byteLength
      } else result.problems.push(metadata.problem)
    } finally { owner.free() }
  }
  return result
}

export async function readTimestampEvidence(writer: LoadedWasmModule<WriterWasmModule>, token: Uint8Array, signedXml: Uint8Array,
  context: WasmTaskControl, retained: number, account: (metadata: OfficeSignatureEvidenceMetadata) => void,
  workBudget: EvidenceWorkBudget, prehashed = false, certificates: readonly Uint8Array[] = []): Promise<LocatedOfficeTimestamp | string> {
  const inputBytes = token.byteLength + signedXml.byteLength + certificates.reduce((total, certificate) => total + certificate.byteLength, 0)
  const maxWorkingBytes = context.budget.maxWorkingBytes - retained - workBudget.cachedBytes
  if (maxWorkingBytes < inputBytes * 2 || inputBytes > context.budget.maxInputBytes || !claimEvidenceBytes(workBudget, inputBytes)) {
    return 'SIGNATURE_TIMESTAMP_BUDGET: 时间戳超过工作内存预算。'
  }
  const stampContext = { ...context, budget: { ...context.budget, maxWorkingBytes } }
  const owner = await writer.module.inspect_signature_timestamp(token, signedXml, stampContext, prehashed, certificates)
  if (!isSignatureWasmInspection(owner)) throw new OfficeSignatureError('WASM_API_MISSING', '时间戳结果缺少所有权接口。')
  try {
    const bytes = owner.copy_material()
    requireIndependentOutput(bytes, writer.memory)
    const metadata = signatureTimestampMetadata(owner.metadata(), stampContext, bytes)
    account(metadata)
    return metadata.timestamp ? { material: metadata.timestamp, bytes } : metadata.problem
  } finally { owner.free() }
}

export async function readOcspEvidence(writer: LoadedWasmModule<WriterWasmModule>, inputs: readonly Uint8Array[],
  context: WasmTaskControl, retained: number, account: (metadata: OfficeSignatureEvidenceMetadata) => void,
  workBudget: EvidenceWorkBudget): Promise<OcspEvidence> {
  const result: OcspEvidence = { responses: [], problems: [], retainedBytes: 0 }
  for (const input of inputs) {
    const maxWorkingBytes = context.budget.maxWorkingBytes - retained - workBudget.cachedBytes - result.retainedBytes
    if (maxWorkingBytes < input.byteLength * 2 || input.byteLength > context.budget.maxInputBytes || !claimEvidenceBytes(workBudget, input.byteLength)) {
      result.problems.push('SIGNATURE_OCSP_BUDGET: OCSP 回执超过工作内存预算。')
      continue
    }
    const evidenceContext = { ...context, budget: { ...context.budget, maxWorkingBytes } }
    const owner = await writer.module.inspect_signature_ocsp(input, evidenceContext)
    if (!isSignatureWasmInspection(owner)) throw new OfficeSignatureError('WASM_API_MISSING', 'OCSP 回执缺少所有权接口。')
    try {
      const bytes = owner.copy_material()
      requireIndependentOutput(bytes, writer.memory)
      const metadata = signatureOcspMetadata(owner.metadata(), evidenceContext, bytes)
      account(metadata)
      if (metadata.ocspResponse) {
        result.responses.push({ material: metadata.ocspResponse, bytes, source: input })
        result.retainedBytes += bytes.byteLength
      } else result.problems.push(metadata.problem)
    } finally { owner.free() }
  }
  return result
}
