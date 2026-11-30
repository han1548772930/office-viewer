import type { SpreadsheetCell } from '../../domain/model.ts'
import type { SheetCellImage, SheetImageResource } from '../../domain/sheet-images.ts'
import type { ExcelCellView, ExcelSheetView } from '../../services/excelViewAdapter.ts'
import type { FormulaPresentation } from './formula-types.ts'
import type { SheetImageRenderStatus } from '../sheet-images/sheet-image-render-cache.ts'

/** URL failures belong to the render owner. The formula result and authored cache remain unchanged. */
export function formulaImageRenderLabel(status?: SheetImageRenderStatus): string {
  return status?.phase === 'ready' ? '' : status?.phase === 'error' ? status.formulaError ?? '#VALUE!' : '#BUSY!'
}

/** Serializable calculated presentation is separate from author hyperlinks/media and render cache handles. */
export function readFormulaPresentation(cell: { metadata?: Record<string, unknown> | null } | undefined): FormulaPresentation | undefined {
  const candidate = cell?.metadata?.formulaPresentation as Partial<FormulaPresentation> | undefined
  if (candidate?.version !== 1) return undefined
  if (candidate.kind === 'hyperlink' && typeof candidate.target === 'string') return candidate as FormulaPresentation
  if (candidate.kind === 'image' && typeof candidate.source === 'string' && typeof candidate.alternateText === 'string'
    && [0, 1, 2, 3].includes(candidate.sizing!) && (candidate.width === undefined || Number.isFinite(candidate.width) && candidate.width >= 0)
    && (candidate.height === undefined || Number.isFinite(candidate.height) && candidate.height >= 0)) return candidate as FormulaPresentation
  return undefined
}

export function effectiveFormulaHyperlink(cell: { hyperlink?: string | null; metadata?: Record<string, unknown> | null } | undefined): string | null | undefined {
  const presentation = readFormulaPresentation(cell)
  return presentation?.kind === 'hyperlink' ? presentation.target : cell?.hyperlink
}
export function formulaPresentationImage(presentation: Extract<FormulaPresentation, { kind: 'image' }>, id: string): SheetCellImage {
  const mimeType = /^data:(image\/(?:png|jpeg|gif|bmp|webp|svg\+xml));/i.exec(presentation.source)?.[1]?.toLowerCase() as SheetImageResource['mimeType'] | undefined
  // External dimensions are deliberately placeholders until the editor-owned media cache decodes the source.
  return { id, resource: { id, name: (presentation.alternateText || 'Formula image').slice(0, 4096), source: presentation.source,
    mimeType: mimeType ?? 'image/png', width: 1, height: 1, byteLength: 0, metadata: { formulaLinkedImage: true } },
    title: presentation.alternateText, altText: presentation.alternateText, metadata: { formulaPresentation: presentation } }
}
export function formulaImageCellId(sheetId: string, row: number, column: number): string { return `formula-image:${sheetId}:${row}:${column}` }
export function effectiveFormulaImage(cell: Pick<SpreadsheetCell, 'image' | 'metadata'> | ExcelCellView | undefined, id: string): SheetCellImage | undefined {
  const presentation = readFormulaPresentation(cell)
  return presentation?.kind === 'image' ? formulaPresentationImage(presentation, id) : cell?.image ?? undefined
}
/** Rendering-only projection. Do not send this sheet back through an author model adapter. */
export function formulaPresentationRenderSheet<T extends ExcelSheetView>(sheet: T): T {
  let changed = false
  const cells = { ...sheet.cells }
  for (const [address, cell] of Object.entries(sheet.cells)) {
    const presentation = readFormulaPresentation(cell)
    if (!presentation) continue
    cells[address] = presentation.kind === 'hyperlink' ? { ...cell, hyperlink: presentation.target }
      : { ...cell, image: formulaPresentationImage(presentation, `formula-image:${sheet.id}:${address}`) }
    changed = true
  }
  return changed ? { ...sheet, cells } : sheet
}
