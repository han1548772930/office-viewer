import type { ShapeRenderInput } from '../../domain/sheet-shapes.ts'
import { assertSheetShapeJson } from './sheet-shape-model.ts'
import { hydrateOfficeImageResource } from '../sheet-images/sheet-image-native-resource.ts'

/** Apply the same byte-backed media normalization to shape paint, SmartArt
 * caches and their native comparison baselines, without resetting geometry. */
export function hydrateImportedShapeMedia<T extends ShapeRenderInput>(raw: T): T {
  assertSheetShapeJson(raw)
  const shape = JSON.parse(JSON.stringify(raw)) as T
  hydrateImportedShapeMediaValues(shape.shapeData)
  for (const key of ['officeShapeSource', 'officeDocumentShapeSource', 'officeSmartArtSource']) {
    const source = shape.metadata?.[key]
    if (source && typeof source === 'object' && !Array.isArray(source) && Reflect.get(source, 'version') === 1) hydrateImportedShapeMediaValues(Reflect.get(source, 'baseline'))
  }
  return shape
}
/** Mutate only the detached import candidate already checked at its boundary. */
export function hydrateImportedShapeMediaValues(value: unknown): void {
  const hydrate = (value: unknown): void => {
    if (!value || typeof value !== 'object') return
    if (Array.isArray(value)) { for (const item of value) hydrate(item); return }
    const object = value as Record<string, unknown>
    if (object.kind === 'picture' && object.picture && typeof object.picture === 'object' && !Array.isArray(object.picture)) {
      const picture = object.picture as Record<string, unknown>
      if (picture.resource !== undefined) picture.resource = hydrateOfficeImageResource(picture.resource)
    }
    for (const [key, child] of Object.entries(object)) if (!['metadata', 'parts', 'package', 'resources'].includes(key)) hydrate(child)
  }
  hydrate(value)
}
