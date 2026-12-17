import { DocDrawingKind } from '../../../domain/document-kinds'
import type { DocumentDrawingShapeDTO, DocumentDrawingGroup } from '../../../domain/document-shapes'

/** Matches the native serializers' semantic fields. Native identity hydration
 * and real object copying may rebind identities without granting old geometry
 * or appearance permission to overwrite a changed current author. */
export function documentShapeNativeSemantic(shape: DocumentDrawingShapeDTO, document: boolean): Record<string, unknown> {
  const value = JSON.parse(JSON.stringify(shape)) as Record<string, unknown>
  for (const key of ['id', 'sheetId', 'metadata', 'officeShapeGeometry', 'officeShapeTransform', 'officeShapeUnmapped', 'officeSmartArtShapes']) delete value[key]
  if (document) { const placement = value.placement as Record<string, unknown>; delete placement.anchor; delete placement.host }
  return value
}
export function rebindDocumentShapeNativeSource(shape: DocumentDrawingShapeDTO, ids: ReadonlyMap<string, string>): void {
  for (const [key, document] of [['officeShapeSource', false], ['officeDocumentShapeSource', true]] as const) {
    const source = shape.metadata?.[key]
    if (!source || typeof source !== 'object' || Array.isArray(source) || Reflect.get(source, 'version') !== 1) continue
    const row = source as Record<string, unknown>, nativeIds = row.nativeIdToShapeId
    if (nativeIds && typeof nativeIds === 'object' && !Array.isArray(nativeIds)) {
      row.nativeIdToShapeId = Object.fromEntries(Object.entries(nativeIds).map(([nativeId, id]) => [nativeId, typeof id === 'string' ? ids.get(id) ?? id : id]))
    }
    const raw = row.baseline
    if (!raw || typeof raw !== 'object' || Array.isArray(raw)) continue
    const baseline = JSON.parse(JSON.stringify(raw)) as Record<string, unknown>
    if (!document) {
      const placement = baseline.placement
      if (placement && typeof placement === 'object' && !Array.isArray(placement)) {
        const value = placement as Record<string, unknown>
        value.anchor = { ...shape.placement.anchor }
        if (shape.placement.host) value.host = { ...shape.placement.host }; else delete value.host
      }
    }
    const connector = (baseline.shapeData as DocumentDrawingShapeDTO['shapeData'] | undefined)?.connector
    if (connector) for (const point of [connector.start, connector.end]) if (point.shapeId && ids.has(point.shapeId)) point.shapeId = ids.get(point.shapeId)!
    row.baseline = baseline
  }
}
/** Picture identity lives in the real block/imageAtom. Its media, affine and
 * old semantic image baseline keep their original meaning when copied. */
export function rebindDocumentImageNativeSource(metadata: Record<string, unknown>, imageIds: ReadonlyMap<string, string>): void {
  const id = metadata.officeImportedImageId
  if (typeof id === 'string' && imageIds.has(id)) metadata.officeImportedImageId = imageIds.get(id)!
  const source = metadata.officeDocumentImageSource
  if (!source || typeof source !== 'object' || Array.isArray(source) || Reflect.get(source, 'version') !== 1) return
  const ids = Reflect.get(source, 'nativeIdToImageId')
  if (ids && typeof ids === 'object' && !Array.isArray(ids)) Reflect.set(source, 'nativeIdToImageId', Object.fromEntries(Object.entries(ids).map(([nativeId, id]) => [nativeId, typeof id === 'string' ? imageIds.get(id) ?? id : id])))
}
/** Rebind an actual copied group's source identities while preserving the old
 * semantic frame/paint. A subsequent move must still invalidate native replay. */
export function rebindDocumentGroupNativeSource(group: DocumentDrawingGroup, shapeIds: ReadonlyMap<string, string>, groupIds: ReadonlyMap<string, string>, imageIds: ReadonlyMap<string, string> = new Map(), chartIds: ReadonlyMap<string, string> = new Map()): void {
  const value = group.metadata?.officeDocumentGroupSource
  if (!value || typeof value !== 'object' || Array.isArray(value) || Reflect.get(value, 'version') !== 1) return
  const source = value as Record<string, unknown>
  const drawingIds = new Map([...shapeIds, ...imageIds, ...chartIds])
  for (const [key, ids] of [['childIds', drawingIds], ['groupIds', groupIds], ['imageIds', imageIds], ['chartIds', chartIds]] as const) {
    const values = source[key]
    if (values && typeof values === 'object' && !Array.isArray(values)) source[key] = Object.fromEntries(Object.entries(values).map(([native, id]) => [native, typeof id === 'string' ? ids.get(id) ?? id : id]))
  }
  const raw = source.baseline
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return
  const baseline = JSON.parse(JSON.stringify(raw)) as Record<string, unknown>
  const authors = baseline.authors
  if (authors && typeof authors === 'object' && !Array.isArray(authors)) baseline.authors = Object.fromEntries(Object.entries(authors).map(([id, value]) => {
    const connector = (value as DocumentDrawingShapeDTO)?.shapeData?.connector
    if (connector) for (const point of [connector.start, connector.end]) if (point.shapeId && shapeIds.has(point.shapeId)) point.shapeId = shapeIds.get(point.shapeId)!
    return [shapeIds.get(id) ?? id, value]
  }))
  for (const [field, ids] of [['images', imageIds], ['charts', chartIds]] as const) {
    const values = baseline[field]
    if (values && typeof values === 'object' && !Array.isArray(values)) baseline[field] = Object.fromEntries(Object.entries(values).map(([id, value]) => [ids.get(id) ?? id, value]))
  }
  const definitions = baseline.groups
  if (definitions && typeof definitions === 'object' && !Array.isArray(definitions)) baseline.groups = Object.fromEntries(Object.entries(definitions).map(([id, value]) => {
    const definition = value as DocumentDrawingGroup
    if (definition && typeof definition === 'object' && Array.isArray(definition.members)) {
      definition.id = groupIds.get(definition.id) ?? definition.id
      definition.members = definition.members.map(member => ({ ...member, id: (member.kind === DocDrawingKind.Group ? groupIds : drawingIds).get(member.id) ?? member.id }))
    }
    return [groupIds.get(id) ?? id, value]
  }))
  source.baseline = baseline
}
