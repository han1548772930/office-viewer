import { assertSheetShapeJson } from './sheet-shape-model.ts'

type RecordValue = Record<string, unknown>
/** Compact comparison proof, not an authenticity or security signature. */
export function sheetShapeProjectionFingerprint(value: unknown): string {
  assertSheetShapeJson(value)
  const stable = (value: unknown): string => Array.isArray(value) ? `[${value.map(stable).join(',')}]` : value !== null && typeof value === 'object'
    ? `{${Object.keys(value).sort().map(key => `${JSON.stringify(key)}:${stable((value as RecordValue)[key])}`).join(',')}}` : JSON.stringify(value)!
  const source = stable(value)
  let low = 0x84222325, high = 0xcbf29ce4
  const feed = (byte: number) => { low = (low ^ byte) >>> 0; high = (Math.imul(high, 0x1b3) + Math.floor(low * 0x1b3 / 0x1_0000_0000) + Math.imul(low, 0x100)) >>> 0; low = Math.imul(low, 0x1b3) >>> 0 }
  // Encode UTF-16 code units explicitly. Neither locale nor property insertion
  // order can change the fixed projection comparison.
  for (let index = 0; index < source.length; index++) { const unit = source.charCodeAt(index); feed(unit & 255); feed(unit >>> 8) }
  return `fnv64-utf16-v1:${source.length}:${high.toString(16).padStart(8, '0')}${low.toString(16).padStart(8, '0')}`
}
const pick = (source: RecordValue, fields: readonly string[]) => Object.fromEntries(fields.filter(key => Object.hasOwn(source, key)).map(key => [key, source[key]]))
export const sheetShapePublicContentProjection = (source: RecordValue): RecordValue => pick(source, ['id', 'name', 'shapeType', 'shapeData'])
export const sheetShapePublicDrawingProjection = (source: RecordValue): RecordValue => pick(source, ['drawingId', 'drawingType', 'name', 'description', 'hidden', 'selectable', 'anchorType', 'axisAlignSheetTransform', 'sheetTransform', 'transform'])
export function sheetShapePublicProjectionProof(content: RecordValue, drawing: RecordValue, author?: unknown) {
  return { version: 1, content: sheetShapeProjectionFingerprint(sheetShapePublicContentProjection(content)), drawing: sheetShapeProjectionFingerprint(sheetShapePublicDrawingProjection(drawing)),
    transform: sheetShapeProjectionFingerprint(pick(drawing, ['transform'])), anchors: sheetShapeProjectionFingerprint(pick(drawing, ['anchorType', 'axisAlignSheetTransform', 'sheetTransform'])),
    axisMarkers: sheetShapeProjectionFingerprint(pick(drawing, ['axisAlignSheetTransform'])), sheetMarkers: sheetShapeProjectionFingerprint(pick(drawing, ['sheetTransform'])),
    ...(author === undefined ? {} : { author: sheetShapeProjectionFingerprint(author) }) }
}
export function sheetShapePublicProjectionState(content: RecordValue, drawing: RecordValue, author?: unknown) {
  const value = drawing.officeSheetShapeProjection, proof = value && typeof value === 'object' && !Array.isArray(value) ? value as RecordValue : {}, current = sheetShapePublicProjectionProof(content, drawing, author), known = proof.version === 1
  return { known, contentMatches: known && proof.content === current.content, drawingMatches: known && proof.drawing === current.drawing,
    authorMatches: known && proof.author === current.author, transformChanged: known && proof.transform !== current.transform, anchorsChanged: known && proof.anchors !== current.anchors,
    axisMarkersChanged: known && proof.axisMarkers !== current.axisMarkers, sheetMarkersChanged: known && proof.sheetMarkers !== current.sheetMarkers }
}
export function sheetShapePublicProjectionMatches(content: RecordValue, drawing: RecordValue, author?: unknown): boolean {
  const state = sheetShapePublicProjectionState(content, drawing, author)
  return state.contentMatches && state.drawingMatches && state.authorMatches
}
