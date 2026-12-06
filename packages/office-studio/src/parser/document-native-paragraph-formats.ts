import type { DocumentBlock } from '../domain/model'
import { cloneModel } from '../domain/serialization'
import { equivalentModelData } from '../platform/commands/model-equivalence'
import { documentParagraphFormat, supportsDocumentParagraphFormatRevision,
  type DocumentParagraphFormatRevision } from '../features/document/model/document-paragraph-format-revisions'

const record = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value)
  ? value as Record<string, unknown> : {}

/** Promotion requires the parser's independent old style cascade and exact
 * property/author evidence. No DOM parsing or guessed old style on the UI thread. */
export function importedDocumentParagraphFormat(block: DocumentBlock, native: Record<string, unknown>, id: string,
  normalizeBlock?: (raw: unknown, id: string) => DocumentBlock): { revision: DocumentParagraphFormatRevision; source: unknown } | undefined {
  if (!normalizeBlock || native.kind !== 'formatting' || native.scope !== 'paragraph'
    || !supportsDocumentParagraphFormatRevision(block)) return
  const source = record(block.metadata.source), details = record(source.details)
  const proof = record(details.officeParagraphFormatRevision), format = record(details.sourceFormat)
  if (proof.version !== 1 || typeof proof.sourceId !== 'string' || proof.sourceId !== native.sourceId
    || (proof.author ?? undefined) !== native.author || (proof.date ?? undefined) !== native.date
    || !equivalentModelData(proof.properties, native.properties)
    || typeof proof.cleanPropertiesXml !== 'string' || proof.currentPropertiesXml !== format.propertiesXml
    || !proof.previous || typeof proof.previous !== 'object') return
  const previous = normalizeBlock(proof.previous, `${block.id}-previous-format`)
  if (!supportsDocumentParagraphFormatRevision(previous)) return
  const clean = { ...details, sourceFormat: { ...format, propertiesXml: proof.cleanPropertiesXml } }
  delete (clean as Record<string, unknown>).officeParagraphFormatRevision
  return { revision: { id, kind: 'formatting', blockId: block.id,
    author: typeof native.author === 'string' ? native.author : '',
    ...(typeof proof.sourceAuthorId === 'string' ? { sourceAuthorId: proof.sourceAuthorId } : {}),
    ...(typeof native.date === 'string' ? { date: native.date } : {}), before: documentParagraphFormat(previous) },
    source: cloneModel({ ...source, details: clean }) }
}
