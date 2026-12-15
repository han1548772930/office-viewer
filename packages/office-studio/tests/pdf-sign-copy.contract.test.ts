import { expect, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { OFFICE_PLATFORM_SERVICES } from '../src/api/office-platform-services.ts'
import { PDF_COMMANDS, pdfUnitsFor } from '../src/api/pdf-facade.ts'
import { assertSignedPdf, preparedPdfSignature, signPdfReservation } from '../src/features/pdf/pdf-certificate-signing.ts'
import { checkPdfRevocation, checkPdfTimestamps } from '../src/features/pdf/pdf-signature-verification.ts'
import type { PdfNativeSignatureReport } from '../src/features/pdf/pdf-signature-verification.ts'

const fingerprint = 'be'.repeat(32)
const request = { unitId: 'p', revision: 3, fileName: 'signed.pdf', signal: new AbortController().signal }
const reservation = () => preparedPdfSignature(new TextEncoder().encode('a'.repeat(24) + '<' + '0'.repeat(131072) + '>end'), 24)

test('truncated, non-minimal and trailing CMS data leave the reservation untouched', async () => {
  const prepared = reservation()
  for (const bytes of [[48, 2, 1], [48, 1, 1, 0], [48, 128, 0, 0], [48, 129, 1, 0], [48, 130, 0, 1, 0]]) {
    await expect(signPdfReservation(prepared, async () => ({ cms: new Uint8Array(bytes), fingerprintSha256: fingerprint }),
      request, () => {})).rejects.toThrow()
    expect(preparedPdfSignature(prepared.bytes, prepared.start).start).toBe(24)
  }
  for (const length of [128, 255, 256, 65532]) {
    const cms = new Uint8Array(length + (length < 256 ? 3 : 4))
    cms.set(length < 256 ? [48, 129, length] : [48, 130, length >> 8, length & 255])
    await expect(signPdfReservation(reservation(), async () => ({ cms, fingerprintSha256: fingerprint }),
      request, () => {})).resolves.toMatchObject({ signedBytes: 27 })
  }
})

test('signer receives just the two immutable byte ranges and can only fill the reserved hex string', async () => {
  const prepared = reservation()
  const result = await signPdfReservation(prepared, async input => {
    expect(await input.content.text()).toBe('a'.repeat(24) + 'end')
    expect(input.capacity).toBe(65536)
    return { cms: Uint8Array.of(48, 1, 255), fingerprintSha256: fingerprint.toUpperCase() }
  }, request, () => {})
  expect(result.file.size).toBe(prepared.bytes.length)
  expect(result.signedBytes).toBe(27)
  expect(await result.file.text()).toBe('a'.repeat(24) + '<3001FF' + '0'.repeat(131066) + '>end')
  expect(() => preparedPdfSignature(prepared.bytes, prepared.start)).toThrow()
  await expect(signPdfReservation(reservation(), async () => ({ cms: new Uint8Array(65537).fill(48),
    fingerprintSha256: fingerprint }), request, () => {})).rejects.toThrow()
})

test('signature validation binds the whole revision, certificate, key use, validity interval and configured trust', async () => {
  const certificate = { fingerprintSha256: fingerprint, digitalSignatureAllowed: true, supportedConstraints: true, notBefore: 1, notAfter: 10 }
  const report: PdfNativeSignatureReport = { id: 'sig', fieldName: 'OfficeSignature', signerName: null, certSubject: null, certIssuer: null,
    subFilter: 'adbe.pkcs7.detached', signingTime: null, detail: '', signedBytes: 27, certificate, trust: 'pinned', currentRevision: true,
    digestValid: true, cryptographicValid: true, status: 'valid' }
  const expected = { fingerprint, signedBytes: 27 }
  assertSignedPdf([report], expected, true, 5)
  const signal = new AbortController().signal
  const digest = 'ac'.repeat(32)
  const timed = await checkPdfTimestamps([{ ...report, signatureSha256: digest },
    { ...report, id: 'other', signatureSha256: '01'.repeat(32) }], async () => ({
    signatureSha256: digest, fingerprintSha256: fingerprint, generatedAtMs: 3000,
  }), signal, () => {})
  expect(timed[0]).toMatchObject({ timestamp: 'verified', verifiedAtMs: 3000 })
  expect(timed[1]?.timestamp).toBe('unknown')
  expect(() => assertSignedPdf(timed.slice(1), expected, true, 5)).toThrow()
  const abort = new AbortController()
  const stalled = checkPdfTimestamps(timed.slice(0, 1), async () => new Promise<never>(() => {}), abort.signal, () => {})
  await Promise.resolve()
  abort.abort()
  await expect(stalled).rejects.toMatchObject({ name: 'AbortError' })
  const status = { fingerprintSha256: fingerprint, status: 'good' as const, thisUpdate: 1, nextUpdate: 253402300799 }
  const good = await checkPdfRevocation([report], async () => status, signal, () => {})
  assertSignedPdf(good, expected, true, 5)
  const authorityFingerprint = 'cd'.repeat(32)
  const issued = { ...report, trust: 'authorityPinned' as const, authorityFingerprint }
  const intermediate = '05'.repeat(32)
  const chained = { ...issued, intermediateFingerprints: [intermediate] }
  for (const state of ['revoked', 'unknown', 'good'] as const) {
    const calls: string[] = []
    const results = await checkPdfRevocation([chained, chained], async ({ fingerprintSha256 }) => {
      calls.push(fingerprintSha256)
      return { ...status, fingerprintSha256, status: fingerprintSha256 === intermediate ? state : 'good' }
    }, signal, () => {})
    expect(calls).toEqual([fingerprint, intermediate, authorityFingerprint])
    expect(results[0]?.authorityRevocation).toBe(state)
    if (state === 'good') assertSignedPdf(results.slice(0, 1), expected, true, 5)
    else expect(() => assertSignedPdf(results.slice(0, 1), expected, false, 5)).toThrow()
  }
  for (const state of ['good', 'revoked', 'unknown'] as const) {
    const calls: string[] = []
    const results = await checkPdfRevocation([issued, issued], async input => {
      calls.push(input.fingerprintSha256)
      return input.fingerprintSha256 === fingerprint ? status : { ...status, fingerprintSha256: authorityFingerprint, status: state }
    }, signal, () => {})
    expect(calls).toEqual([fingerprint, authorityFingerprint])
    expect(results[0]).toMatchObject({ revocation: 'good', authorityRevocation: state,
      trust: state === 'revoked' ? 'blocked' : 'authorityPinned' })
    if (state === 'good') assertSignedPdf(results.slice(0, 1), expected, true, 5)
    else expect(() => assertSignedPdf(results.slice(0, 1), expected, false, 5)).toThrow()
  }
  for (const patch of [{ status: 'revoked' }, { nextUpdate: 2 }, { fingerprintSha256: '11'.repeat(32) }] as const) {
    const checked = await checkPdfRevocation([report], async () => ({ ...status, ...patch }), signal, () => {})
    expect(() => assertSignedPdf(checked, expected, false, 5)).toThrow()
  }
  const controller = new AbortController()
  const pending = checkPdfRevocation([report], () => new Promise(() => {}), controller.signal, () => {})
  controller.abort()
  await expect(pending).rejects.toThrow()
  for (const patch of [{ signedBytes: 26 }, { trust: 'untrusted' }, { currentRevision: false }, { cryptographicValid: false },
    { certificate: { ...certificate, digitalSignatureAllowed: false } }, { certificate: { ...certificate, fingerprintSha256: '00'.repeat(32) } }] as const) {
    expect(() => assertSignedPdf([{ ...report, ...patch }], expected, true, 5)).toThrow()
  }
  expect(() => assertSignedPdf([report], expected, false, 11)).toThrow()
  expect(() => assertSignedPdf([report, report], expected, false, 5)).toThrow()
})

test('copy permissions and signer identity are rechecked before any document reaches the provider', async t => {
  let calls = 0
  const signer = async () => { calls++; throw new Error('unexpected call') }
  const studio = new OfficeStudio(), units = pdfUnitsFor(studio), pdf = units.create()
  t.onTestFinished(() => studio.dispose())
  expect(pdf.canSignCopy()).toBe(false)
  const service = studio.provideService(OFFICE_PLATFORM_SERVICES.pdfSigner, signer)
  expect(pdf.canSignCopy()).toBe(true)
  const deny = units.providePermission(pdf.getId(), context => context.operation !== 'copy')
  await expect(pdf.signCopy()).rejects.toThrow()
  deny.dispose()
  const pending = studio.executeCommand(PDF_COMMANDS.signCopy, { unitId: pdf.getId() })
  service.dispose()
  studio.provideService(OFFICE_PLATFORM_SERVICES.pdfSigner, signer)
  await expect(pending).rejects.toThrow()
  expect(calls).toBe(0)
})


test('aborting an unresponsive signer settles immediately and ignores any late envelope', async () => {
  const controller = new AbortController(), prepared = reservation()
  let complete!: (input: { cms: Uint8Array; fingerprintSha256: string }) => void
  const pending = signPdfReservation(prepared, () => new Promise(resolve => { complete = resolve }),
    { ...request, signal: controller.signal }, () => {})
  controller.abort()
  await expect(pending).rejects.toBe(controller.signal.reason)
  complete({ cms: Uint8Array.of(48, 0), fingerprintSha256: fingerprint })
  await Promise.resolve()
  expect(preparedPdfSignature(prepared.bytes, prepared.start).bytes).toBe(prepared.bytes)
})
