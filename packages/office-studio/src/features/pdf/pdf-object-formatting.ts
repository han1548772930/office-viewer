import { normalizeContentObject, type PdfContentObject, type PdfContentObjectInput } from './pdf-content-object-model.ts'

type FormatGroup = 'text' | 'shape' | 'line' | 'divider'
export interface PdfObjectFormatting {
  readonly group: FormatGroup
  readonly patch: Readonly<Partial<PdfContentObjectInput>>
}

function formattingGroup(kind: string): FormatGroup | undefined {
  if (kind === 'text' || kind === 'paragraph' || kind === 'list') return 'text'
  if (kind === 'rectangle' || kind === 'ellipse') return 'shape'
  if (kind === 'line' || kind === 'divider') return kind
}

/** Capture appearance independently of placement and authored contents. */
export function pdfObjectFormatting(object: PdfContentObject): PdfObjectFormatting | undefined {
  const group = formattingGroup(object.kind)
  if (!group) return undefined
  const { fill, stroke, lineWidth, fontName, fontSize, bold, italic, textColor, alignment, wrap, direction, dividerStyle } = object
  const frame = { fill, stroke, lineWidth }
  const patch = group === 'text' ? { ...frame, fontName, fontSize, bold, italic, textColor, alignment, wrap, direction }
    : group === 'divider' ? { stroke, lineWidth, dividerStyle } : frame
  return { group, patch }
}

export function pdfFormattingPatch(format: PdfObjectFormatting, target: PdfContentObject): Readonly<Partial<PdfContentObjectInput>> | undefined {
  return formattingGroup(target.kind) === format.group ? format.patch : undefined
}

export function pdfClearFormattingPatch(object: PdfContentObject): Readonly<Partial<PdfContentObjectInput>> | undefined {
  if (!formattingGroup(object.kind)) return undefined
  const defaults = normalizeContentObject({
    ...object, fill: undefined, stroke: undefined, lineWidth: undefined, dividerStyle: undefined,
    fontName: undefined, fontSize: undefined, bold: undefined, italic: undefined, textColor: undefined,
    alignment: undefined, wrap: undefined, direction: undefined,
  })
  return pdfObjectFormatting({ ...defaults, id: object.id, basisRotation: object.basisRotation })?.patch
}
