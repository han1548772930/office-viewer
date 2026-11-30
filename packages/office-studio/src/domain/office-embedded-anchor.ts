/** The serializable author position is owned by the host, independently of
 * the service session currently displaying the embedded child. */
export const OFFICE_EMBEDDED_SHEET_TAB = 'officeEmbeddedSheetTab'
export const OFFICE_EMBEDDED_SHEET_DRAWING = 'officeEmbeddedSheetDrawing'
export const OFFICE_EMBEDDED_DOC_BLOCK = 'officeEmbeddedDocBlock'

export interface OfficeEmbeddedSheetTarget { subUnitId: string }

export interface OfficeEmbeddedAnchor {
  version: 1
  embeddingId: string
  childId: string
  parentUnitId?: string
  displayTarget?: OfficeEmbeddedSheetTarget
}
export type OfficeEmbeddedSheetTab = OfficeEmbeddedAnchor

function validIdentity(value: unknown): value is string {
  return typeof value === 'string' && Boolean(value.trim()) && !/\p{Cc}/u.test(value)
    && new TextEncoder().encode(value).byteLength <= 256
}

export function readOfficeEmbeddedAnchor(value: unknown): OfficeEmbeddedAnchor | undefined {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return undefined
  const { version, embeddingId, childId, parentUnitId, displayTarget } = value as Partial<OfficeEmbeddedAnchor>
  if (version !== 1 || !validIdentity(embeddingId) || !validIdentity(childId)
    || parentUnitId !== undefined && !validIdentity(parentUnitId)
    || displayTarget !== undefined && !validIdentity(displayTarget?.subUnitId)) return undefined
  return { version, embeddingId, childId,
    ...(parentUnitId === undefined ? {} : { parentUnitId }),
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
