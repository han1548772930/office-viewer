import { PdfObjectKind } from './pdf-kinds.ts'
import { numberingOrdinal } from '../document/model/document-numbering-format.ts'
import type { PdfAnnotationBounds } from './pdf-annotation-model.ts'
import { normalizeContentObject, storedContentObjects, validateContentObjectEdits, type NativePdfContentObject,
  type PdfContentObject } from './pdf-content-object-model.ts'
import type { PdfPage } from './pdf-page-plan.ts'
import { pdfPrintPages } from './pdf-print.ts'

const positions = ['header-left', 'header-center', 'header-right', 'footer-left', 'footer-center', 'footer-right'] as const
const formats = ['decimal', 'decimalDash', 'upperRoman', 'lowerRoman', 'upperLetter', 'lowerLetter'] as const

export interface PdfPageNumberSettings {
  readonly start: number
  readonly position: typeof positions[number]
  readonly format: typeof formats[number]
  /** Font size in physical PDF points. */
  readonly fontSize: number
}

export type PdfPageNumberChange =
  | { type: 'apply'; pageIds: readonly string[]; settings: Readonly<PdfPageNumberSettings> }
  | { type: 'remove'; pageIds: readonly string[] }

export type PdfPageNumberScope = 'all' | 'current' | 'selection' | 'custom'
export interface PdfPageNumberTarget {
  readonly pages: readonly PdfPage[]
  readonly currentPageId?: string
  readonly selectedPageIds?: readonly string[]
}

export const DEFAULT_PDF_PAGE_NUMBER_SETTINGS: Readonly<PdfPageNumberSettings> = Object.freeze({
  start: 1, position: 'footer-center', format: 'decimal', fontSize: 11,
})

const numberId = /^office-page-number-[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/

/** IDs persist in the native author index and identify fields after reopening. */
export function isPdfPageNumberObject(object: Pick<PdfContentObject, 'id' | 'kind'>): boolean {
  return object.kind === PdfObjectKind.TEXT && numberId.test(object.id)
}

function selectedPages(pages: readonly PdfPage[], ids: readonly string[]): readonly PdfPage[] {
  if (!Array.isArray(ids) || !ids.length || ids.length > pages.length || ids.some(id => typeof id !== 'string' || !id.trim())) {
    throw new RangeError('请选择有效的 PDF 页面。')
  }
  const selected = new Set(ids)
  if (selected.size !== ids.length) throw new TypeError('PDF 页码范围有重复页面。')
  const ordered = pages.filter(page => selected.delete(page.id))
  if (selected.size) throw new RangeError('所选 PDF 页面已变化。')
  return ordered
}

export function selectPdfPageNumberIds(target: PdfPageNumberTarget, scope: PdfPageNumberScope, ranges = ''): readonly string[] {
  if (scope === 'selection') return selectedPages(target.pages, target.selectedPageIds ?? []).map(page => page.id)
  if (scope === 'custom' && !ranges.trim()) throw new RangeError('请输入需要设置页码的页面范围。')
  return pdfPrintPages(target.pages, { scope, currentPageId: target.currentPageId, pageRanges: ranges }).map(page => page.id)
}

export function validatePdfPageNumberSettings(settings: PdfPageNumberSettings, count: number): void {
  if (!settings || !Number.isSafeInteger(settings.start) || settings.start < 1
    || !Number.isSafeInteger(settings.start + (count - 1)) || !positions.includes(settings.position)
    || !formats.includes(settings.format) || !Number.isFinite(settings.fontSize) || settings.fontSize < 1 || settings.fontSize > 288) {
    throw new RangeError('PDF 页码起始值、位置或样式无效。')
  }
}

function pageNumberText(number: number, format: PdfPageNumberSettings['format']): string {
  if (format === 'decimalDash') return `- ${number} -`
  const ordinal = numberingOrdinal(number, format)
  if (!ordinal.recognized) throw new RangeError('所选样式无法表示该页码。')
  return ordinal.text
}

function appearance(page: PdfPage, text: string, settings: PdfPageNumberSettings) {
  const { fontSize, position } = settings
  const rotated = page.rotation === 90 || page.rotation === 270
  const [width, height] = rotated ? [page.height, page.width] : [page.width, page.height]
  const textWidth = (text.length + 1.5) * fontSize, lineHeight = fontSize * 1.55
  if (!Number.isFinite(width) || !Number.isFinite(height) || width < textWidth || height < lineHeight) {
    throw new RangeError('页码在当前页面上放不下，请调小字号或调整编号样式。')
  }
  // Page geometry already accounts for the effective CropBox and UserUnit.
  const insetX = Math.min(18, (width - textWidth) / 2), insetY = Math.min(18, (height - lineHeight) / 2)
  const alignment = position.endsWith('-left') ? 'left' : position.endsWith('-right') ? 'right' : 'center'
  const left = alignment === 'left' ? insetX : alignment === 'right' ? width - insetX - textWidth : (width - textWidth) / 2
  const top = position.startsWith('header') ? insetY : height - insetY - lineHeight
  const bounds: PdfAnnotationBounds = [left / width, top / height, Math.min(1, (left + textWidth) / width),
    Math.min(1, (top + lineHeight) / height)]
  return normalizeContentObject({ kind: 'text', bounds, alignment, text, fontName: 'Helvetica', fontSize, wrap: false })
}

function sameObject(before: PdfContentObject, after: PdfContentObject): boolean {
  const fields = Object.keys(after) as (keyof PdfContentObject)[]
  return fields.length === Object.keys(before).length && fields.every(field => {
    const a = before[field], b = after[field]
    if (Array.isArray(a) && Array.isArray(b)) return a.length === b.length && a.every((value, index) => value === b[index])
    return a === b
  })
}

/** Produce one author candidate. Targets use the current physical order and
 * source objects are materialized only on pages touched by the operation. */
export function changePdfPageNumbers(pages: readonly PdfPage[], change: PdfPageNumberChange,
  nativeObjectsBySource: ReadonlyMap<number, readonly NativePdfContentObject[]>): readonly PdfPage[] {
  if (!change || change.type !== 'apply' && change.type !== 'remove') throw new TypeError('PDF 页码操作无效。')
  const selected = selectedPages(pages, change.pageIds)
  if (change.type === 'apply') validatePdfPageNumberSettings(change.settings, selected.length)
  const updated = new Map<string, PdfPage>()
  for (const [index, page] of selected.entries()) {
    const objects = storedContentObjects(page, page.sourceIndex === null ? [] : nativeObjectsBySource.get(page.sourceIndex) ?? [])
    if (objects.some(object => isPdfPageNumberObject(object) && object.locked)) throw new Error('请先解锁目标页面上的页码。')
    const numberIndex = objects.findIndex(isPdfPageNumberObject)
    if (change.type === 'remove') {
      if (numberIndex < 0) continue
      updated.set(page.id, { ...page, contentObjects: Object.freeze(objects.filter(object => !isPdfPageNumberObject(object))) })
      continue
    }
    const previous = objects[numberIndex]
    const result = pageNumberText(change.settings.start + index, change.settings.format)
    let id = previous?.id
    if (!id) {
      do { id = 'office-page-number-' + crypto.randomUUID() } while (objects.some(object => object.id === id))
    }
    const field: PdfContentObject = Object.freeze({ ...appearance(page, result, change.settings), ...(previous?.visible === false ? { visible: false } : {}), id, basisRotation: page.rotation })
    if (previous && sameObject(previous, field)) continue
    const next = [...objects]
    next.splice(previous ? numberIndex : next.length, previous ? 1 : 0, field)
    updated.set(page.id, { ...page, contentObjects: Object.freeze(next) })
  }
  if (!updated.size) return pages
  const candidate = pages.map(page => updated.get(page.id) ?? page)
  validateContentObjectEdits(candidate)
  return candidate
}
