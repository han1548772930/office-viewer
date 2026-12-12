import type { PdfAnnotation, PdfAnnotationBounds, PdfPoint } from '../../features/pdf/pdf-annotation-model.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { PDF_BUILTIN_STAMPS, PDF_CUSTOM_IMAGE_STAMP, PDF_CUSTOM_TEXT_STAMP, type PdfBuiltinStamp } from '../../features/pdf/pdf-stamps.ts'

export const PDF_STAMP_GROUPS = [
  { id: 'dynamic', title: '动态图章' },
  { id: 'standard', title: '标准图章' },
  { id: 'signature', title: '签署图章' },
  { id: 'expired', title: '状态图章' },
] as const

// Accepted physical sizes for the supplemental catalog. Page projection and
// bounds share the existing PDF insertion model; these are not Univer defaults.
const stampSize: Readonly<Record<PdfBuiltinStamp, readonly [number, number]>> = {
  D_Approved: [328, 58],
  D_Received: [328, 58],
  D_Reviewed: [328, 58],
  D_Revised: [328, 58],
  Expired: [146, 41],
  SB_Approved: [168, 39],
  SB_Completed: [169, 39],
  SB_Confidential: [222, 39],
  SB_Draft: [119, 37],
  SB_Final: [101, 39],
  SB_ForComment: [223, 39],
  SB_ForPublicRelease: [318, 39],
  SB_InformationOnly: [289, 40],
  SB_NotApproved: [236, 38],
  SB_NotForPublicRelease: [386, 38],
  SB_PreliminaryResults: [332, 38],
  SB_Revised: [139, 39],
  SB_Void: [94, 38],
  SH_InitialHere: [158, 42],
  SH_SignHere: [175, 42],
  SH_Witness: [165, 42],
}

type ClientRect = Readonly<Pick<DOMRectReadOnly, 'left' | 'top' | 'right' | 'bottom'>>

function validClientRect(rect: ClientRect): boolean {
  return [rect.left, rect.top, rect.right, rect.bottom, rect.right - rect.left, rect.bottom - rect.top].every(Number.isFinite)
    && rect.left < rect.right && rect.top < rect.bottom
}

export function pdfStampCenter(paper: ClientRect, viewport: ClientRect): PdfPoint | undefined {
  if (!validClientRect(paper) || !validClientRect(viewport)) return
  const left = Math.max(paper.left, viewport.left), right = Math.min(paper.right, viewport.right)
  const top = Math.max(paper.top, viewport.top), bottom = Math.min(paper.bottom, viewport.bottom)
  if (left >= right || top >= bottom) return
  return [(left / 2 + right / 2 - paper.left) / (paper.right - paper.left),
    (top / 2 + bottom / 2 - paper.top) / (paper.bottom - paper.top)]
}

export function pdfStampBounds(name: PdfBuiltinStamp, [x, y]: PdfPoint, page: PdfPage): PdfAnnotationBounds | undefined {
  if (![x, y, page.width, page.height].every(Number.isFinite) || x < 0 || x > 1 || y < 0 || y > 1
    || page.width <= 0 || page.height <= 0 || ![0, 90, 180, 270].includes(page.rotation) || !stampSize[name]) return
  const turned = page.rotation % 180 !== 0
  const width = turned ? page.height : page.width, height = turned ? page.width : page.height
  const [sizeX, sizeY] = stampSize[name]
  const scale = Math.min(1, .95 * width / sizeX, .95 * height / sizeY)
  const w = sizeX * scale / width, h = sizeY * scale / height
  if (![w, h].every(value => Number.isFinite(value) && value > 0 && value <= 1)) return
  const left = Math.max(0, Math.min(1 - w, x - w / 2)), top = Math.max(0, Math.min(1 - h, y - h / 2))
  return [left, top, Math.min(1, left + w), Math.min(1, top + h)]
}

export function pdfStampDate(now: Date): string {
  const month = String(now.getMonth() + 1).padStart(2, '0'), day = String(now.getDate()).padStart(2, '0')
  return `${String(now.getFullYear()).padStart(4, '0')}-${month}-${day}`
}

export function pdfStampLabel(stamp: PdfAnnotation): string {
  if (stamp.stampName === PDF_CUSTOM_IMAGE_STAMP) return stamp.content || '自定义图片图章'
  if (stamp.stampName === PDF_CUSTOM_TEXT_STAMP) return stamp.content || '自定义文字图章'
  return PDF_BUILTIN_STAMPS.find(({ name }) => name === stamp.stampName)?.label ?? stamp.stampName ?? '图章'
}
