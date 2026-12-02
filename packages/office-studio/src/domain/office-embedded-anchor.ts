import { readOfficeEmbeddedSnapshot, type OfficeEmbeddedSnapshot } from './office-embedded-snapshot'
import { readOfficeEmbedSource, type OfficeEmbedSource, type OfficeEmbedSourceMeta } from './office-embed'

/** The serializable author position is owned by the host, independently of
 * the service session currently displaying the embedded child. */
export const OFFICE_EMBEDDED_SHEET_TAB = 'officeEmbeddedSheetTab'
export const OFFICE_EMBEDDED_SHEET_DRAWING = 'officeEmbeddedSheetDrawing'
export const OFFICE_EMBEDDED_DOC_BLOCK = 'officeEmbeddedDocBlock'
export const OFFICE_EMBEDDED_DOC_INLINE = 'officeEmbeddedDocInline'

export interface OfficeEmbeddedSheetTarget { subUnitId: string }

export interface OfficeEmbeddedAnchor {
  version: 1
  embeddingId: string
  childId: string
  parentUnitId?: string
  displayTarget?: OfficeEmbeddedSheetTarget
  snapshot?: OfficeEmbeddedSnapshot
  /** Parent-owned attachment at insertion/import, retained across online edits. */
  originalSnapshot?: OfficeEmbeddedSnapshot
  source?: OfficeEmbedSource
  interaction?: 'readonly' | 'interactive'
  sourceMeta?: OfficeEmbedSourceMeta
}
export type OfficeEmbeddedSheetTab = OfficeEmbeddedAnchor

function validIdentity(value: unknown): value is string {
  return typeof value === 'string' && Boolean(value.trim()) && !/\p{Cc}/u.test(value)
    && new TextEncoder().encode(value).byteLength <= 256
}

export function readOfficeEmbeddedAnchor(value: unknown): OfficeEmbeddedAnchor | undefined {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return undefined
  const { version, embeddingId, childId, parentUnitId, displayTarget, snapshot: rawSnapshot,
    originalSnapshot: rawOriginal, source: rawSource, interaction, sourceMeta } = value as Partial<OfficeEmbeddedAnchor>
  if (version !== 1 || !validIdentity(embeddingId) || !validIdentity(childId)
    || parentUnitId !== undefined && !validIdentity(parentUnitId)
    || displayTarget !== undefined && !validIdentity(displayTarget?.subUnitId)) return undefined
  const snapshot = rawSnapshot === undefined ? undefined : readOfficeEmbeddedSnapshot(rawSnapshot, childId)
  if (rawSnapshot !== undefined && !snapshot) return undefined
  const originalId = rawOriginal?.model?.id
  const originalSnapshot = rawOriginal === undefined ? undefined : validIdentity(originalId) ? readOfficeEmbeddedSnapshot(rawOriginal, originalId) : undefined
  if (rawOriginal !== undefined && !originalSnapshot) return undefined
  const source = rawSource === undefined ? undefined : readOfficeEmbedSource(rawSource)
  if (rawSource !== undefined && !source || interaction !== undefined && interaction !== 'readonly' && interaction !== 'interactive'
    || sourceMeta !== undefined && (!sourceMeta || typeof sourceMeta !== 'object' || Array.isArray(sourceMeta))) return undefined
  return { version, embeddingId, childId,
    ...(parentUnitId === undefined ? {} : { parentUnitId }),
    ...(snapshot === undefined ? {} : { snapshot }),
    ...(originalSnapshot === undefined ? {} : { originalSnapshot }),
    ...(source === undefined ? {} : { source }),
    ...(interaction === undefined ? {} : { interaction }),
    ...(sourceMeta === undefined ? {} : { sourceMeta }),
    ...(displayTarget === undefined ? {} : { displayTarget: { subUnitId: displayTarget.subUnitId } }) }
}

export function readOfficeEmbeddedSheetTab(metadata?: Record<string, unknown>): OfficeEmbeddedSheetTab | undefined {
  return readOfficeEmbeddedAnchor(metadata?.[OFFICE_EMBEDDED_SHEET_TAB])
}

export function readOfficeEmbeddedSheetDrawing(metadata?: Record<string, unknown>): OfficeEmbeddedAnchor | undefined {
  return readOfficeEmbeddedAnchor(metadata?.[OFFICE_EMBEDDED_SHEET_DRAWING])
}

export function readOfficeEmbeddedDocBlock(metadata?: Record<string, unknown>): OfficeEmbeddedAnchor | undefined {
  return readOfficeEmbeddedAnchor(metadata?.[OFFICE_EMBEDDED_DOC_BLOCK])
}

export function readOfficeEmbeddedDocInline(metadata?: Record<string, unknown>): OfficeEmbeddedAnchor | undefined {
  return readOfficeEmbeddedAnchor(metadata?.[OFFICE_EMBEDDED_DOC_INLINE])
}
