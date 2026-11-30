import type { DocumentGlossaryEntry, DocumentModel } from '../../../domain/model'

export function documentGlossaryEntries(model: DocumentModel): readonly DocumentGlossaryEntry[] {
  const entries = model.metadata?.documentGlossaryEntries
  if (!Array.isArray(entries)) return []
  return entries.filter((entry): entry is DocumentGlossaryEntry => {
    if (!entry || typeof entry !== 'object' || !Array.isArray(entry.blocks) || !entry.blocks.length) return false
    return typeof entry.id === 'string' && !!entry.id.trim() && typeof entry.name === 'string' && !!entry.name.trim()
      && (entry.nativeIndex === undefined || Number.isSafeInteger(entry.nativeIndex) && entry.nativeIndex >= 0)
      && (entry.gallery === undefined || typeof entry.gallery === 'string')
      && (entry.category === undefined || typeof entry.category === 'string')
      && (entry.description === undefined || typeof entry.description === 'string')
  })
}
