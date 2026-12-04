export type DocumentPermissionObjectAddress =
  | { kind: 'section'; segmentId: string; id: string }
  | { kind: 'paragraph'; segmentId: string; id: string }
  | { kind: 'entity'; segmentId: string; entityType: string; id: string }

const valid = (value: string) => typeof value === 'string' && value.trim().length > 0 && value.length <= 4096

function identity(value: string): string {
  if (!valid(value)) throw new TypeError('文档权限对象身份无效。')
  return encodeURIComponent(value)
}
function segment(value: string): string {
  if (typeof value !== 'string' || value.length > 4096) throw new TypeError('文档权限内容区身份无效。')
  return encodeURIComponent(value)
}

export const getDocumentSectionPermissionObjectId = (segmentId: string, sectionId: string): string => `section/${segment(segmentId)}/${identity(sectionId)}`
export const getDocumentParagraphPermissionObjectId = (segmentId: string, paragraphId: string): string => `paragraph/${segment(segmentId)}/${identity(paragraphId)}`
export const getDocumentEntityPermissionObjectId = (segmentId: string, entityType: string, entityId: string): string => `entity/${segment(segmentId)}/${identity(entityType)}/${identity(entityId)}`

/** Fixed object paths are URI-encoded components; raw IDs are never split. */
export function parseDocumentPermissionObjectId(value: string): DocumentPermissionObjectAddress | undefined {
  if (typeof value !== 'string') return undefined
  const parts = value.split('/')
  try {
    if ((parts[0] === 'section' || parts[0] === 'paragraph') && parts.length === 3) {
      const segmentId = decodeURIComponent(parts[1]!), id = decodeURIComponent(parts[2]!)
      if (valid(id) && segmentId.length <= 4096) return { kind: parts[0], segmentId, id }
    }
    if (parts[0] === 'entity' && parts.length === 4) {
      const segmentId = decodeURIComponent(parts[1]!), entityType = decodeURIComponent(parts[2]!), id = decodeURIComponent(parts[3]!)
      if (valid(id) && valid(entityType) && segmentId.length <= 4096) return { kind: 'entity', segmentId, entityType, id }
    }
  } catch { return undefined }
  return undefined
}
