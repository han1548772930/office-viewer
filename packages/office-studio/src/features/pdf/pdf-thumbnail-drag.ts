export interface PdfThumbnailDrop { index: number; after: boolean }

/** The marker and final insertion use the same fixed-height virtual rows. */
export function pdfThumbnailDropAt(count: number, rowHeight: number, scrollTop: number, offset: number): PdfThumbnailDrop | undefined {
  if (!Number.isSafeInteger(count) || count <= 0 || ![rowHeight, scrollTop, offset].every(Number.isFinite) || rowHeight <= 0) return
  const position = Math.max(0, scrollTop + offset)
  const index = Math.min(count - 1, Math.floor(position / rowHeight))
  return { index, after: position >= (index + .5) * rowHeight }
}

export function pdfThumbnailFinalIndex(source: number, target: PdfThumbnailDrop): number {
  const boundary = target.index + Number(target.after)
  return boundary - Number(source < boundary)
}

/** Adapt Univer ScrollTimer's edge-distance movement to a thumbnail scroller.
 * Symmetric 15px edges and a 24px frame cap keep small sidebars controllable. */
export function pdfThumbnailEdgeDelta(offset: number, height: number): number {
  if (!Number.isFinite(offset) || !Number.isFinite(height) || height <= 0 || offset < 0 || offset > height) return 0
  const inset = Math.min(15, height / 3)
  return offset < inset ? Math.max(-24, offset - inset) : offset > height - inset ? Math.min(24, offset - height + inset) : 0
}
