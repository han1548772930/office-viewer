import type { DocumentLayout } from './document-layout-types'

export type DocumentFitMode = 'none' | 'fit-width'
export type DocumentFitTarget = 'viewport' | 'container'
export type DocumentFitAlign = 'center' | 'start'
export type DocumentFitPaddingX = number | `${number}%`

export interface DocumentFitToWidthOptions {
  mode?: DocumentFitMode
  target?: DocumentFitTarget
  paddingX?: DocumentFitPaddingX
  minScale?: number
  maxScale?: number
  align?: DocumentFitAlign
}

// Reviewed against fixed Univer 1.6.3 config.ts and doc-view-scale.ts
// (fbd23961232b6704a14c4ff91ab567f20d89023e, Apache-2.0). These are
// desktop defaults; the mobile preset does not change this public contract.
export const DEFAULT_DOCUMENT_FIT_TO_WIDTH_OPTIONS = {
  mode: 'none' as DocumentFitMode,
  target: 'viewport' as DocumentFitTarget,
  paddingX: 20 as DocumentFitPaddingX,
  minScale: 1,
  maxScale: undefined as number | undefined,
  align: 'center' as DocumentFitAlign,
}

export function normalizeDocumentFitToWidthOptions(options?: DocumentFitToWidthOptions) {
  return { ...DEFAULT_DOCUMENT_FIT_TO_WIDTH_OPTIONS, ...options }
}

export function resolveDocumentFitPaddingX(availableWidth: number, paddingX: DocumentFitPaddingX | undefined): number {
  if (typeof paddingX === 'number') return Number.isFinite(paddingX) ? paddingX : 0
  if (typeof paddingX === 'string') {
    const value = paddingX.trim()
    if (value.endsWith('%')) {
      const percent = Number(value.slice(0, -1))
      return Number.isFinite(percent) ? availableWidth * percent / 100 : 0
    }
  }
  return 0
}

export function calcDocumentFitToWidthScale(params: {
  availableWidth: number; baseWidth: number; options?: DocumentFitToWidthOptions
}): number {
  const options = normalizeDocumentFitToWidthOptions(params.options)
  if (options.mode !== 'fit-width') return 1
  if (!Number.isFinite(params.availableWidth) || !Number.isFinite(params.baseWidth) || params.baseWidth <= 0) return 1
  const availableWidth = Math.max(0, params.availableWidth - resolveDocumentFitPaddingX(params.availableWidth, options.paddingX) * 2)
  return Math.min(options.maxScale ?? Number.POSITIVE_INFINITY, Math.max(options.minScale, availableWidth / params.baseWidth))
}

export function resolveDocumentFitBaseWidth(params: {
  documentFlavor?: 'traditional' | 'modern' | number
  documentStylePageWidth?: number
  skeletonPageWidth?: number
}): number {
  const { documentStylePageWidth, skeletonPageWidth } = params
  if (documentStylePageWidth != null && Number.isFinite(documentStylePageWidth) && documentStylePageWidth > 0) return documentStylePageWidth
  // MODERN_DOCUMENT_WIDTH[MEDIUM] in the same fixed core page-size.ts.
  if (params.documentFlavor === 'modern' || params.documentFlavor === 2) return 960
  if (skeletonPageWidth != null && Number.isFinite(skeletonPageWidth) && skeletonPageWidth > 0) return skeletonPageWidth
  return 960
}

export function resolveDocumentViewScale(userZoomRatio: number, fitToWidthScale: number): number {
  return userZoomRatio * fitToWidthScale
}

export function resolveDocumentFitContainer(container: HTMLElement | string | undefined, ownerDocument: Document): HTMLElement | undefined {
  if (container == null) return undefined
  return typeof container === 'string'
    ? ownerDocument.querySelector<HTMLElement>(container) ?? ownerDocument.getElementById(container) ?? undefined
    : container
}

/** The fixed render controller disables only this exact three-option combination. */
export function documentFitHorizontalScrollbarEnabled(options?: DocumentFitToWidthOptions): boolean {
  return !(options?.mode === 'fit-width' && options.target === 'container' && options.align === 'start')
}

export interface DocumentHorizontalView {
  /** Start alignment is applied only for fit-width; otherwise keep normal centering. */
  pageAlign?: DocumentFitAlign
  /** CSS pixels, resolved from the configured fit target rather than user zoom. */
  pagePaddingX?: number
}
type HorizontalLayout = Pick<DocumentLayout, 'width' | 'pages'>
type HorizontalViewport = DocumentHorizontalView & { width: number; zoom: number }

export function documentViewZoomScale(zoom: number): number {
  return Number.isFinite(zoom) && zoom >= 0 ? zoom / 100 : 1
}

/** One origin for Canvas, native input, hit testing, navigation and caret scrolling. */
export function documentHorizontalSceneOrigin(layout: HorizontalLayout, viewport: HorizontalViewport): number {
  const scale = documentViewZoomScale(viewport.zoom)
  if (viewport.pageAlign === 'start') return (viewport.pagePaddingX ?? 0) - (layout.pages[0]?.x ?? 0) * scale
  return Math.max(0, (viewport.width - layout.width * scale) / 2)
}

/** Substitute only the outer margins; physical gaps between pages stay unchanged. */
export function documentHorizontalSceneExtent(layout: HorizontalLayout, viewport: HorizontalViewport): number {
  const scale = documentViewZoomScale(viewport.zoom)
  return viewport.pageAlign === 'start'
    ? Math.max(0, (layout.width - (layout.pages[0]?.x ?? 0) * 2) * scale + (viewport.pagePaddingX ?? 0) * 2)
    : layout.width * scale
}
