import type { PdfFilePermissionSettings, PdfProtectionOptions } from '../../api/pdf-facade.ts'

export type PdfReaderPermissions = Required<PdfFilePermissionSettings>
export type PdfProtectionDraft = Pick<PdfProtectionOptions, 'openingPassword' | 'ownerPassword'> & {
  openingConfirmation: string
  ownerConfirmation: string
}

export const PDF_READER_PERMISSION_FIELDS = [
  { key: 'modify', label: '编辑页面内容' },
  { key: 'assemble', label: '整理页面' },
  { key: 'annotate', label: '添加和编辑批注' },
  { key: 'fill', label: '填写表单' },
  { key: 'copy', label: '复制和导出内容' },
  { key: 'print', label: '打印' },
  { key: 'highQualityPrint', label: '高质量打印' },
] as const satisfies ReadonlyArray<{ key: keyof PdfReaderPermissions; label: string }>

export function pdfReaderPermissionDraft(source?: Readonly<PdfReaderPermissions> | null): PdfReaderPermissions {
  return {
    modify: source?.modify ?? true,
    assemble: source?.assemble ?? true,
    annotate: source?.annotate ?? true,
    fill: source?.fill ?? true,
    copy: source?.copy ?? true,
    print: source?.print ?? true,
    highQualityPrint: source?.highQualityPrint ?? true,
  }
}

function validPassword(value: string): boolean {
  return value.length <= 127 && !/[\u0000\ud800-\udfff]/u.test(value) && new TextEncoder().encode(value).byteLength <= 127
}

export function pdfProtectionDraftError(draft: PdfProtectionDraft, permissions: PdfReaderPermissions): string {
  if (!draft.ownerPassword) return '请输入所有者密码。'
  if (!validPassword(draft.openingPassword) || !validPassword(draft.ownerPassword)) {
    return '密码必须是有效文字，且不能含空字符或超过 127 个 UTF-8 字节。'
  }
  if (draft.openingConfirmation !== draft.openingPassword || draft.ownerConfirmation !== draft.ownerPassword) {
    return '两次输入的密码不一致。'
  }
  if (draft.openingPassword === draft.ownerPassword && Object.values(permissions).some(value => !value)) {
    return '限制读者权限时，所有者密码必须与打开密码不同。'
  }
  return ''
}
