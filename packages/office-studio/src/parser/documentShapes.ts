import type { DocumentModel } from '../domain/model.ts'
import type { DocumentDrawingShapeDTO } from '../domain/document-shapes.ts'
import { assertSheetShapeJson } from '../features/sheet-shapes/sheet-shape-model.ts'
import { normalizeDocumentShape, normalizeDocumentShapes } from '../features/document/shapes/document-shape-model.ts'
import { normalizeDocumentDrawingState } from '../features/document/shapes/document-drawing-state.ts'
import { documentShapePlaceholderIndex } from '../features/document/shapes/document-shape-anchors.ts'

/** The parser established the actual native drawing/resource identity before
 * the one Duke parse. Domain paragraph/run/host IDs are rebound only to its
 * current real U+FFFC reference, never guessed from an Office local node ID. */
export function applyImportedDocumentShapes(model: DocumentModel, value: unknown, state: unknown): void {
  if (value === undefined || value === null) return
  assertSheetShapeJson(value)
  if (!Array.isArray(value)) throw new TypeError('Office 文档形状集合无效。')
  const anchors = documentShapePlaceholderIndex(model), authors = value.map(normalizeDocumentShape), shapes: DocumentDrawingShapeDTO[] = []
  for (const author of authors) {
    const anchor = anchors.get(author.id)
    if (!anchor) throw new RangeError('原生 Office 形状缺少当前内容区中的实际引用。')
    const { host: _oldHost, ...placement } = author.placement
    shapes.push({ ...author, placement: { ...placement, anchor: { paragraphId: anchor.paragraph.id, runId: anchor.run.id },
      ...(anchor.host ? { host: { ...anchor.host } } : {}) } })
  }
  model.shapes = normalizeDocumentShapes(shapes, model)
  if (state !== undefined && state !== null) {
    assertSheetShapeJson(state)
    const detached = JSON.parse(JSON.stringify(state))
    // Rebind group host identities to the actual children in this import. A
    // native proof may retain old document section IDs from the prior author.
    for (const group of detached.groups ?? []) delete group.host
    model.drawingState = normalizeDocumentDrawingState(detached, model)
  }
}
