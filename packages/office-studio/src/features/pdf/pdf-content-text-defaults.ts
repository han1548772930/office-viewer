import { PdfObjectKind } from './pdf-kinds.ts'
import type { PdfContentObjectInput } from './pdf-content-object-model.ts'
import type { PdfAnnotationColor } from './pdf-annotation-model.ts'
import { pdfStructuredKind } from './pdf-structured-content.ts'
import type { PdfPage } from './pdf-page-plan.ts'

/** New text defaults from Univer 1.6.3 Ap/ap/yp/op and core DEFAULT_STYLES.
 * Apply at insertion only; omitted styles in existing snapshots keep their
 * original normalization and native-file semantics. */
export const DEFAULT_PDF_TEXT_INSERTION_STYLE = Object.freeze({
  fontName: 'Arial',
  fontSize: 12,
  textColor: Object.freeze([17 / 255, 17 / 255, 17 / 255]) as PdfAnnotationColor,
})

export function withPdfTextInsertionDefaults(input: PdfContentObjectInput, page?: Pick<PdfPage, 'width' | 'height' | 'rotation'>): PdfContentObjectInput {
  if (input.kind === PdfObjectKind.TEXT ? input.wordArt !== undefined : !pdfStructuredKind(input.kind)) return input
  return { ...input,
    fontName: input.fontName ?? DEFAULT_PDF_TEXT_INSERTION_STYLE.fontName,
    fontSize: input.fontSize ?? DEFAULT_PDF_TEXT_INSERTION_STYLE.fontSize,
    textColor: input.textColor ?? DEFAULT_PDF_TEXT_INSERTION_STYLE.textColor,
    ...(input.kind === PdfObjectKind.LIST ? { autoFit: input.autoFit ?? 'none' } : {}),
    ...(input.kind === PdfObjectKind.PARAGRAPH ? { autoFit: input.autoFit ?? 'resizeShape',
      ...(page ? { autoFitMinHeight: input.autoFitMinHeight ?? (input.bounds[3] - input.bounds[1]) * (page.rotation % 180 === 0 ? page.height : page.width) } : {}) } : {}),
  }
}
