import { expect, test } from 'vitest'
import { pdfProtectionDraftError, pdfReaderPermissionDraft } from '../src/components/pdf/pdf-protection-form.ts'

function passwords(opening: string, owner: string) {
  return { openingPassword: opening, openingConfirmation: opening, ownerPassword: owner, ownerConfirmation: owner }
}

test('PDF protection accepts blank opening passwords and validates UTF-8 byte counts', () => {
  const permissions = pdfReaderPermissionDraft()
  expect(pdfProtectionDraftError(passwords('', ''), permissions)).toContain('所有者密码')
  expect(pdfProtectionDraftError(passwords('', '密'.repeat(42) + 'a'), permissions)).toBe('')
  expect(pdfProtectionDraftError(passwords('密'.repeat(43), 'owner'), permissions)).toContain('127')
  expect(pdfProtectionDraftError(passwords('', '\u0000'), permissions)).toContain('空字符')
  expect(pdfProtectionDraftError(passwords('', '\ud800'), permissions)).toContain('有效文字')
  expect(pdfProtectionDraftError(passwords('', '🔒'.repeat(30)), permissions)).toBe('')
})

test('PDF protection requires matching confirmations and distinct credentials when permissions are restricted', () => {
  const permissions = pdfReaderPermissionDraft()
  expect(pdfProtectionDraftError(passwords('same', 'same'), permissions)).toBe('')
  expect(pdfProtectionDraftError({ ...passwords('reader', 'owner'), openingConfirmation: '' }, permissions)).toContain('不一致')
  const original = Object.freeze({ ...permissions, copy: false, print: false, highQualityPrint: false })
  const changed = pdfReaderPermissionDraft(original)
  expect(changed).toEqual(original)
  expect(pdfProtectionDraftError(passwords('same', 'same'), changed)).toContain('必须')
  expect(pdfProtectionDraftError(passwords('', 'owner'), changed)).toBe('')
  changed.copy = true
  expect(original.copy).toBe(false)
})
