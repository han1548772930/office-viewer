import type { PdfAnnotation, PdfAnnotationBounds, PdfPoint } from '../../features/pdf/pdf-annotation-model.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { PDF_BUILTIN_STAMPS, type PdfBuiltinStamp } from '../../features/pdf/pdf-stamps.ts'

export const PDF_STAMP_GROUPS = [
  { id: 'dynamic', title: '动态图章' },
  { id: 'standard', title: '标准图章' },
  { id: 'signature', title: '签署图章' },
  { id: 'expired', title: '状态图章' },
] as const

// ONLYOFFICE web-comp 99dbe255, SDK PDF annotation stamps/en-EN.json, xfrm.ext rounded to PDF points.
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

export function pdfStampCenter(paper: ClientRect, viewport: ClientRect): PdfPoint {
  const left = Math.max(paper.left, viewport.left), right = Math.min(paper.right, viewport.right)
  const top = Math.max(paper.top, viewport.top), bottom = Math.min(paper.bottom, viewport.bottom)
  if (left >= right || top >= bottom) return [.5, .5]
  return [((left + right) / 2 - paper.left) / (paper.right - paper.left),
    ((top + bottom) / 2 - paper.top) / (paper.bottom - paper.top)]
}

export function pdfStampBounds(name: PdfBuiltinStamp, [x, y]: PdfPoint, page: PdfPage): PdfAnnotationBounds {
  const turned = page.rotation % 180 !== 0
  const width = turned ? page.height : page.width, height = turned ? page.width : page.height
  const [sizeX, sizeY] = stampSize[name]
  const scale = Math.min(1, .95 * width / sizeX, .95 * height / sizeY)
  const w = sizeX * scale / width, h = sizeY * scale / height
  const left = Math.max(0, Math.min(1 - w, x - w / 2)), top = Math.max(0, Math.min(1 - h, y - h / 2))
  return [left, top, Math.min(1, left + w), Math.min(1, top + h)]
}

export function pdfStampDate(now: Date): string {
  const month = String(now.getMonth() + 1).padStart(2, '0'), day = String(now.getDate()).padStart(2, '0')
  return `${String(now.getFullYear()).padStart(4, '0')}-${month}-${day}`
}

export function pdfStampLabel(stamp: PdfAnnotation): string {
  return PDF_BUILTIN_STAMPS.find(({ name }) => name === stamp.stampName)?.label ?? stamp.stampName ?? '图章'
}
