import { PdfObjectKind } from './pdf-kinds.ts'
import type { PdfContentObject, PdfContentObjectInput } from './pdf-content-object-model.ts'
import type { PdfImageTransform } from './pdf-workbench-actions.ts'

/** Rotate about the existing center or reflect the cropped image in its local axes. */
export function pdfImageTransformPatch(object: PdfContentObject, transform: PdfImageTransform): Partial<PdfContentObjectInput> | undefined {
  if (object.kind !== PdfObjectKind.IMAGE) return undefined
  switch (transform) {
    case 'rotate-left': return { angle: (object.angle + 270) % 360 }
    case 'rotate-right': return { angle: (object.angle + 90) % 360 }
    case 'flip-horizontal': return { flipX: !object.flipX }
    case 'flip-vertical': return { flipY: !object.flipY }
  }
}
