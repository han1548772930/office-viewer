/** Persisted PDF discriminants. Object, annotation and form text are distinct domains. */
export const PdfStructuredType = {
  PARAGRAPH: 'paragraph',
  TABLE: 'table',
  LIST: 'list',
} as const

export const PdfObjectKind = {
  TEXT: 'text',
  RECTANGLE: 'rectangle',
  ELLIPSE: 'ellipse',
  LINE: 'line',
  IMAGE: 'image',
  DIVIDER: 'divider',
  ...PdfStructuredType,
} as const

export const PDF_SELECT_OBJECT_TOOL = 'select-object'

export const PdfAnnotationType = {
  HIGHLIGHT: 'highlight',
  UNDERLINE: 'underline',
  STRIKEOUT: 'strikeout',
  SQUIGGLY: 'squiggly',
  INK: 'ink',
  TEXT: 'text',
  STAMP: 'stamp',
} as const

export const PDF_MARKER_KINDS = [
  PdfAnnotationType.HIGHLIGHT, PdfAnnotationType.UNDERLINE, PdfAnnotationType.STRIKEOUT, PdfAnnotationType.SQUIGGLY,
] as const
export type PdfMarkerKind = typeof PDF_MARKER_KINDS[number]

export function isPdfMarker(kind: unknown): kind is PdfMarkerKind {
  return PDF_MARKER_KINDS.some(value => value === kind)
}

export const PdfFieldKind = {
  TEXT: 'text',
  CHECKBOX: 'checkbox',
  RADIO: 'radio',
  DROPDOWN: 'dropdown',
  LIST: 'list',
} as const
export type PdfFormKind = typeof PdfFieldKind[keyof typeof PdfFieldKind]

export const PdfFieldValueKind = {
  TEXT: 'text',
  BUTTON: 'button',
  CHOICE: 'choice',
} as const

/** Multiple widget types share a single value format on the Worker boundary. */
export const pdfValueKindByField = {
  [PdfFieldKind.TEXT]: PdfFieldValueKind.TEXT,
  [PdfFieldKind.CHECKBOX]: PdfFieldValueKind.BUTTON,
  [PdfFieldKind.RADIO]: PdfFieldValueKind.BUTTON,
  [PdfFieldKind.DROPDOWN]: PdfFieldValueKind.CHOICE,
  [PdfFieldKind.LIST]: PdfFieldValueKind.CHOICE,
} as const satisfies Record<PdfFormKind, typeof PdfFieldValueKind[keyof typeof PdfFieldValueKind]>

export function isPdfFormKind(kind: unknown): kind is PdfFormKind {
  return typeof kind === 'string' && Object.hasOwn(pdfValueKindByField, kind)
}
