import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'

const record = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}

/** Local section blocks introduce the next section; public descriptors terminate
 * their section. Their stable IDs can therefore differ after an API splice. */
export function documentPublicSectionId(model: DocumentModel, localSectionId: string): string {
  if (localSectionId === 'first') {
    const source = record(model.metadata?.univerBodyFirstSectionSource)
    return typeof source.sectionId === 'string' && source.sectionId ? source.sectionId : 'first'
  }
  const block = model.blocks.find(block => block.type === DocBlockType.SectionBreak && block.id === localSectionId)
  return typeof block?.metadata?.documentPublicSectionId === 'string' ? block.metadata.documentPublicSectionId : localSectionId
}

export function documentLocalSectionId(model: DocumentModel, publicSectionId: string): string | undefined {
  const ids = ['first', ...model.blocks.filter(block => block.type === DocBlockType.SectionBreak).map(block => block.id)]
  const matches = ids.filter(id => documentPublicSectionId(model, id) === publicSectionId)
  if (matches.length > 1) throw new RangeError('文档公开节身份重复。')
  return matches[0]
}

export function setDocumentPublicSectionId(model: DocumentModel, localSectionId: string, publicSectionId: string): void {
  if (!publicSectionId.trim() || publicSectionId.length > 4096) throw new TypeError('文档公开节身份无效。')
  if (localSectionId === 'first') {
    model.metadata ??= {}
    model.metadata.univerBodyFirstSectionSource = { ...record(model.metadata.univerBodyFirstSectionSource), sectionId: publicSectionId }
  }
  else {
    const block = model.blocks.find(block => block.type === DocBlockType.SectionBreak && block.id === localSectionId)
    if (!block) throw new RangeError('文档节来源不存在。')
    block.metadata ??= {}
    block.metadata.documentPublicSectionId = publicSectionId
  }
}
