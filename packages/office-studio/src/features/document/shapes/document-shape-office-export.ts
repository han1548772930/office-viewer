import type { DocumentModel } from '../../../domain/model.ts'
import { normalizeDocumentShapes } from './document-shape-model.ts'
import { assertDocumentShapePlaceholders } from './document-shape-anchors.ts'
import { shapeWithOfficeNativeGeometry } from '../../sheet-drawings/shape-native-export.ts'

/** Local affine shape data and document placement keep separate ownership.
 * The native writer supplies the paragraph/page origin through wp:anchor. */
export function documentWithOfficeShapeGeometry(document: DocumentModel): DocumentModel {
  if (!document.shapes?.length) return document
  assertDocumentShapePlaceholders(document)
  return { ...document, shapes: normalizeDocumentShapes(document.shapes).map(shape => shapeWithOfficeNativeGeometry(shape)) }
}
