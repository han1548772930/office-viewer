import type { DocumentModel } from '../../../domain/model'
import { documentUsesTraditionalPagination } from './document-paragraph-pagination'

/** Public UNSPECIFIED stays 0; legacy project snapshots with local 0 keep
 * their existing Traditional semantics until public provenance says otherwise. */
export function documentPublicFlavor(model: Pick<DocumentModel, 'metadata'>): number {
  const raw = model.metadata?.documentFlavor
  const style = model.metadata?.documentStyle
  const styled = style && typeof style === 'object' && !Array.isArray(style) ? Reflect.get(style, 'documentFlavor') : undefined
  const flavor = raw ?? styled
  if (typeof flavor === 'number') return flavor === 0 && documentUsesTraditionalPagination(model) ? 1 : flavor
  return documentUsesTraditionalPagination(model) ? 1 : 0
}
