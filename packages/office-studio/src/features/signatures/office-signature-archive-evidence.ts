import type { SignatureWasmArchiveEvidence } from '../../parser/wasm-modules.ts'
import { signatureMaterialBytes } from './office-signature-material.ts'
import type { OfficeRevocationEvidence } from './office-signature-revocation.ts'

export type CollectOfficeArchiveEvidence = (evidence: OfficeRevocationEvidence, timestampIndex?: number) => void

export function officeArchiveEvidence() {
  const sources: Uint8Array[] = []
  const descriptors: SignatureWasmArchiveEvidence[] = []
  const seen = new WeakMap<ArrayBufferLike, Set<string>>()
  const add = (kind: SignatureWasmArchiveEvidence['kind'], bytes: Uint8Array, timestampIndex: number | undefined) => {
    let keys = seen.get(bytes.buffer)
    if (!keys) seen.set(bytes.buffer, keys = new Set())
    const key = `${kind}/${timestampIndex ?? ''}/${bytes.byteOffset}/${bytes.byteLength}`
    if (keys.has(key)) return
    keys.add(key)
    descriptors.push({ kind, ...(timestampIndex !== undefined ? { timestampIndex } : {}) })
    sources.push(bytes)
  }
  const collect: CollectOfficeArchiveEvidence = (evidence, timestampIndex) => {
    for (const certificate of evidence.certificates) add('certificate', signatureMaterialBytes(certificate.bytes, certificate.material.der), timestampIndex)
    for (const list of evidence.lists) if (list.source) add('crl', list.source, timestampIndex)
    for (const response of evidence.responses) if (response.source) add('ocsp', response.source, timestampIndex)
  }
  return { collect, sources, descriptors }
}
