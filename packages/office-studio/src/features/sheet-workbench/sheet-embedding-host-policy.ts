import type { SheetDrawingShapeDTO } from '../../domain/sheet-drawings'
import { OFFICE_EMBEDDED_SHEET_DRAWING } from '../../domain/office-embedded-anchor'

export interface SheetEmbeddingHostPolicy {
  allowTransform: boolean
  resizeBehavior: 'free' | 'aspect-ratio' | 'height-auto' | 'disabled'
  aspectRatio?: number
  runtimeMountMode: 'always' | 'stage2'
}

/** The public floating host context is author data, not the child's edit mode. */
export function sheetEmbeddingHostPolicy(shape: Pick<SheetDrawingShapeDTO, 'metadata'>): SheetEmbeddingHostPolicy | undefined {
  // Full snapshot validation belongs to the anchor cache, outside projection.
  const anchor = shape.metadata?.[OFFICE_EMBEDDED_SHEET_DRAWING]
  if (!anchor || typeof anchor !== 'object' || Array.isArray(anchor)
    || Reflect.get(anchor, 'version') !== 1 || typeof Reflect.get(anchor, 'embeddingId') !== 'string'
    || typeof Reflect.get(anchor, 'childId') !== 'string') return
  const raw = shape.metadata?.officeEmbedHostContext
  const value = raw && typeof raw === 'object' && !Array.isArray(raw) ? raw as Record<string, unknown> : {}
  const resizeBehavior = ['free', 'aspect-ratio', 'height-auto', 'disabled'].includes(String(value.resizeBehavior))
    ? value.resizeBehavior as SheetEmbeddingHostPolicy['resizeBehavior'] : 'free'
  return { allowTransform: value.allowTransform !== false, resizeBehavior,
    ...(typeof value.aspectRatio === 'number' && Number.isFinite(value.aspectRatio) && value.aspectRatio > 0 ? { aspectRatio: value.aspectRatio } : {}),
    runtimeMountMode: value.runtimeMountMode === 'stage2' ? 'stage2' : 'always' }
}
