import type { PdfAnnotationColor } from './pdf-annotation-model.ts'

type PdfStampGroup = 'dynamic' | 'expired' | 'standard' | 'signature'
const green: PdfAnnotationColor = Object.freeze([14 / 255, 138 / 255, 38 / 255])
const blue: PdfAnnotationColor = Object.freeze([78 / 255, 128 / 255, 245 / 255])
const red: PdfAnnotationColor = Object.freeze([242 / 255, 61 / 255, 61 / 255])
const orange: PdfAnnotationColor = Object.freeze([1, 142 / 255, 0])
const purple: PdfAnnotationColor = Object.freeze([128 / 255, 0, 133 / 255])

// Retain the accepted stamp identifiers, colors and groups. This supplemental
// catalog is not established by the fixed Univer STAMP enum alone.
const catalog = [
  ['D_Approved', '已批准（动态）', green, 'dynamic'],
  ['D_Received', '已接收', blue, 'dynamic'],
  ['D_Reviewed', '已审核', blue, 'dynamic'],
  ['D_Revised', '已修订（动态）', blue, 'dynamic'],
  ['Expired', '已过期', purple, 'expired'],
  ['SB_Approved', '已批准', green, 'standard'],
  ['SB_Completed', '已完成', green, 'standard'],
  ['SB_Confidential', '机密', blue, 'standard'],
  ['SB_Draft', '草稿', orange, 'standard'],
  ['SB_Final', '最终版', green, 'standard'],
  ['SB_ForComment', '供评论', blue, 'standard'],
  ['SB_ForPublicRelease', '可公开发布', blue, 'standard'],
  ['SB_InformationOnly', '仅供参考', blue, 'standard'],
  ['SB_NotApproved', '未批准', red, 'standard'],
  ['SB_NotForPublicRelease', '不可公开发布', blue, 'standard'],
  ['SB_PreliminaryResults', '初步结果', blue, 'standard'],
  ['SB_Revised', '已修订', blue, 'standard'],
  ['SB_Void', '作废', red, 'standard'],
  ['SH_InitialHere', '在此签首字母', blue, 'signature'],
  ['SH_SignHere', '在此签名', red, 'signature'],
  ['SH_Witness', '见证人', orange, 'signature'],
] as const satisfies readonly (readonly [string, string, PdfAnnotationColor, PdfStampGroup])[]

export type PdfBuiltinStamp = typeof catalog[number][0]
export const PDF_BUILTIN_STAMPS = Object.freeze(catalog.map(([name, label, color, group]) =>
  Object.freeze({ name, label, color, group })))

export function isPdfBuiltinStamp(value: unknown): value is PdfBuiltinStamp {
  return PDF_BUILTIN_STAMPS.some(stamp => stamp.name === value)
}


/** Project extension. The annotation Contents is the editable, single-line stamp label. */
export const PDF_CUSTOM_TEXT_STAMP = 'OfficeViewerCustomText' as const

export function validPdfStampText(value: unknown): value is string {
  return typeof value === 'string' && !!value.trim() && !/[\u0000-\u001f\u007f-\u009f\u2028\u2029\ud800-\udfff]/u.test(value)
    && Array.from(value).length <= 127
}

export const PDF_CUSTOM_IMAGE_STAMP = 'OfficeViewerCustomImage' as const
