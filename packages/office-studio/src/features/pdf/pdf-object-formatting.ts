import { normalizeContentObject, type PdfContentObject, type PdfContentObjectInput } from './pdf-content-object-model.ts'
import { normalizePdfWordArt } from './pdf-word-art.ts'

type FormatGroup = 'text' | 'shape' | 'line' | 'divider' | 'wordArt'
export interface PdfObjectFormatting {
  readonly group: FormatGroup
  readonly patch: Readonly<Partial<PdfContentObjectInput>>
}

function formattingGroup({ kind, wordArt }: PdfContentObject): FormatGroup | undefined {
  if (wordArt) return 'wordArt'
  if (kind === 'text' || kind === 'paragraph' || kind === 'list') return 'text'
  if (kind === 'rectangle' || kind === 'ellipse') return 'shape'
  if (kind === 'line' || kind === 'divider') return kind
}

/** Capture appearance independently of placement and authored contents. */
export function pdfObjectFormatting(object: PdfContentObject): PdfObjectFormatting | undefined {
  const group = formattingGroup(object)
  if (!group) return undefined
  const { fill, stroke, lineWidth, fontName, fontSize, bold, italic, textColor, alignment, wrap, direction, dividerStyle, wordArt } = object
  const frame = { fill, stroke, lineWidth }
  const patch = group === 'text' || group === 'wordArt' ? { ...frame, fontName, fontSize, bold, italic, textColor, alignment, wrap, direction, wordArt }
    : group === 'divider' ? { stroke, lineWidth, dividerStyle } : frame
  return { group, patch }
}

export function pdfFormattingPatch(format: PdfObjectFormatting, target: PdfContentObject): Readonly<Partial<PdfContentObjectInput>> | undefined {
  return formattingGroup(target) === format.group ? format.patch : undefined
}

export function pdfClearFormattingPatch(object: PdfContentObject): Readonly<Partial<PdfContentObjectInput>> | undefined {
  if (!formattingGroup(object)) return undefined
  const defaults = normalizeContentObject({
    ...object, fill: undefined, stroke: undefined, lineWidth: undefined, dividerStyle: undefined,
    fontName: undefined, fontSize: undefined, bold: undefined, italic: undefined, textColor: undefined,
    alignment: undefined, wrap: undefined, direction: undefined,
    wordArt: object.wordArt && normalizePdfWordArt({ preset: object.wordArt.preset }),
  })
  return pdfObjectFormatting({ ...defaults, id: object.id, basisRotation: object.basisRotation })?.patch
}
