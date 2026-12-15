import type { PdfPage } from './pdf-page-plan.ts'
import type { PdfNamedNavigation } from './pdf-link-model.ts'
import { normalizePdfDestination, type PdfDestination } from './pdf-destination.ts'

export type PdfOutlineChange =
  | { readonly kind: 'add'; readonly id: string; readonly parentId: string | null;
    readonly index: number; readonly title: string; readonly pageId: string | null; readonly expanded?: boolean; readonly destination?: PdfDestination; readonly navigation?: PdfNamedNavigation }
  | { readonly kind: 'update'; readonly id: string; readonly title?: string;
    readonly pageId?: string | null; readonly expanded?: boolean; readonly destination?: PdfDestination; readonly navigation?: PdfNamedNavigation }
  | { readonly kind: 'move'; readonly id: string; readonly parentId: string | null; readonly index: number }
  | { readonly kind: 'delete'; readonly id: string }

export type NativePdfOutlineEdit =
  | (Omit<Extract<PdfOutlineChange, { kind: 'add' }>, 'pageId' | 'navigation'> & { readonly pageIndex: number | null })
  | (Omit<Extract<PdfOutlineChange, { kind: 'update' }>, 'pageId' | 'destination' | 'navigation'> &
    { readonly target?: { readonly kind: 'page'; readonly pageIndex: number; readonly destination?: PdfDestination } | { readonly kind: 'none' | PdfNamedNavigation } })
  | Extract<PdfOutlineChange, { kind: 'move' | 'delete' }>

export function nativePdfOutlineEdits(changes: readonly PdfOutlineChange[], pages: readonly PdfPage[]): NativePdfOutlineEdit[] {
  if (!Array.isArray(changes) || changes.length > 8000) throw new TypeError('Invalid PDF outline edits.')
  const encoder = new TextEncoder()
  const ids = new Map(pages.map((page, index) => [page.id, index]))
  let textBytes = 0
  function validId(id: unknown): id is string {
    return typeof id === 'string' && !!id.trim() && id.length <= 256 && !/[\x00-\x1f\x7f]/.test(id)
      && encoder.encode(id).length <= 256
  }
  function checkedTitle(title: string): string {
    if (typeof title !== 'string' || !title.trim() || title.length > 16_384 || /[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]/.test(title)) {
      throw new TypeError('Invalid PDF bookmark title.')
    }
    const bytes = encoder.encode(title).length
    textBytes += bytes
    if (bytes > 16_384 || textBytes > 2 * 1024 * 1024) throw new RangeError('PDF bookmark titles exceed their budget.')
    return title
  }
  function pageIndex(pageId: string): number {
    const index = ids.get(pageId)
    if (index === undefined) throw new RangeError('PDF bookmark target does not exist.')
    return index
  }
  const edits: NativePdfOutlineEdit[] = []
  function convert(change: PdfOutlineChange): NativePdfOutlineEdit {
    if (!change || !validId(change.id)) throw new TypeError('Invalid PDF bookmark identifier.')
    const { id, kind } = change
    const destination = kind === 'add' || kind === 'update' ? change.destination : undefined
    if ('navigation' in change && change.navigation !== undefined
      && (change.pageId != null || destination !== undefined || !['first', 'last', 'previous', 'next'].includes(change.navigation))) {
      throw new TypeError('Invalid PDF bookmark navigation.')
    }
    if (destination !== undefined && (!('pageId' in change) || !change.pageId)) throw new TypeError('PDF destination requires an explicit target page.')
    const view = destination === undefined ? {} : { destination: normalizePdfDestination(destination) }
    if (kind === 'add' || kind === 'move') {
      const { parentId, index } = change
      if (parentId !== null && !validId(parentId) || !Number.isSafeInteger(index) || index < 0 || index > 4000) {
        throw new TypeError('Invalid PDF bookmark placement.')
      }
      if (kind === 'move') return { kind, id, parentId, index }
      if (!/^office-outline-.+$/.test(id)) throw new TypeError('Invalid authored PDF bookmark identifier.')
      const expanded = change.expanded ?? false
      if (typeof expanded !== 'boolean') throw new TypeError('Invalid PDF bookmark expansion state.')
      return { kind, id, parentId, index, title: checkedTitle(change.title), expanded,
        ...view,
        pageIndex: change.pageId === null ? null : pageIndex(change.pageId) }
    }
    if (kind === 'update') {
      const { title, expanded, pageId } = change
      if (expanded !== undefined && typeof expanded !== 'boolean') throw new TypeError('Invalid PDF bookmark expansion state.')
      return { kind, id,
        ...(title === undefined ? {} : { title: checkedTitle(title) }),
        ...(expanded === undefined ? {} : { expanded }),
        ...(change.navigation ? { target: { kind: change.navigation } }
          : pageId === undefined ? {} : { target: pageId === null ? { kind: 'none' as const } : { kind: 'page' as const, pageIndex: pageIndex(pageId), ...view } }),
      }
    }
    if (kind === 'delete') return { kind, id }
    throw new TypeError('Invalid PDF bookmark edit type.')
  }
  for (const change of changes) {
    edits.push(convert(change))
    // Keep the native Add contract. Both operations belong to one atomic outline edit.
    if (change.kind === 'add' && change.navigation) edits.push({ kind: 'update', id: change.id, target: { kind: change.navigation } })
  }
  if (edits.length > 8000) throw new RangeError('Too many PDF bookmark operations.')
  return edits
}

/** Copy a queued UI edit through the same canonical validation as native IO. */
export function snapshotPdfOutlineChange(change: PdfOutlineChange, pages: readonly PdfPage[]): PdfOutlineChange {
  const [native, follow] = nativePdfOutlineEdits([change], pages) as [NativePdfOutlineEdit, NativePdfOutlineEdit?]
  if (native.kind === 'add') {
    const { pageIndex, ...entry } = native
    const action = follow?.kind === 'update' && follow.target?.kind
    return Object.freeze({ ...entry, pageId: pageIndex === null ? null : pages[pageIndex]!.id,
      ...(action && action !== 'none' && action !== 'page' && { navigation: action }) })
  }
  if (native.kind === 'update') {
    const { target, ...entry } = native
    return Object.freeze({ ...entry, ...(target === undefined ? {} : target.kind === 'none' ? { pageId: null }
      : target.kind !== 'page' ? { navigation: target.kind }
      : { pageId: pages[target.pageIndex]!.id, ...(target.destination === undefined ? {} : { destination: target.destination }) }) })
  }
  return Object.freeze({ ...native })
}
