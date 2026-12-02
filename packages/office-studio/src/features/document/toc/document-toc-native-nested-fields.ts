import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentId } from '../model/document-model'
import { isDocumentTextBoundary } from '../model/document-story'
import { documentFieldRetainsNestedFields, documentTextFieldParagraphs, documentTextFieldRanges, documentTextFields,
  setDocumentTextFields, type DocumentTextField, type DocumentTextFieldRange } from '../model/document-text-fields'

const record = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)
const fieldSource = (field: DocumentTextField) => record(field.metadata?.source) ? field.metadata.source : {}

/** The parser's nested offsets belong to each parent's UTF-16 cached result.
 * Convert only complete, current caches into the ordinary paragraph/field graph.
 * Incomplete provenance remains intact and keeps the existing safe unavailable state. */
export function prepareDocumentTocNativeNestedFields(model: DocumentModel, tocId: string): DocumentModel | undefined {
  const paragraphs = documentTextFieldParagraphs(model), ranges = documentTextFieldRanges(model)
  const ids = new Set(model.blocks.filter(block => record(block.metadata.documentToc) && block.metadata.documentToc.id === tocId).map(block => block.id))
  const outers = ranges.filter(range => range.field.field.toUpperCase() === 'TOC' && documentFieldRetainsNestedFields(range.field)
    && paragraphs.some(paragraph => ids.has(paragraph.block.id) && paragraph.absoluteStart >= range.startParagraph.absoluteStart
      && paragraph.absoluteStart <= range.endParagraph.absoluteStart))
  if (!outers.length) return undefined
  const candidate = cloneModel(model), blocks = new Map(documentTextFieldParagraphs(candidate).map(paragraph => [paragraph.block.id, paragraph.block]))
  let count = 0
  for (const outer of outers) {
    const cached = paragraphs.filter(paragraph => paragraph.absoluteStart >= outer.startParagraph.absoluteStart
      && paragraph.absoluteStart <= outer.endParagraph.absoluteStart).map(paragraph => paragraph.text.slice(
      paragraph.block.id === outer.block.id ? outer.field.startOffset : 0,
      paragraph.block.id === outer.endParagraph.block.id ? outer.field.endOffset : undefined)).join('\n')
    if (outer.field.cachedResult !== cached) return undefined
    const cleanSource = (field: DocumentTextField, nested: unknown): DocumentTextField => {
      const source = cloneModel(fieldSource(field)); delete source.nestedFields
      return { ...field, metadata: { ...field.metadata, source,
        officeTocNativeNestedFields: { version: 1, cachedResult: field.cachedResult ?? '', nestedFields: cloneModel(nested) } } }
    }
    const endpoint = (absolute: number) => paragraphs.find(paragraph => absolute >= paragraph.absoluteStart && absolute <= paragraph.absoluteEnd)
    const walk = (declared: unknown, parentStart: number, parentEnd: number, parentId: string, depth: number): boolean => {
      if (!Array.isArray(declared) || depth > 64) return false
      let cursor = parentStart
      for (const value of declared) {
        if (++count > 100_000 || !record(value) || typeof value.field !== 'string' || !value.field.trim()
          || typeof value.instruction !== 'string' || value.instruction.trim().split(/\s+/)[0]?.toUpperCase() !== value.field.toUpperCase()
          || typeof value.startOffset !== 'number' || !Number.isSafeInteger(value.startOffset) || value.startOffset < 0
          || typeof value.endOffset !== 'number' || !Number.isSafeInteger(value.endOffset) || value.endOffset < value.startOffset
          || value.endOffset > parentEnd - parentStart || value.locked !== undefined && typeof value.locked !== 'boolean'
          || value.containsNestedFields !== undefined && typeof value.containsNestedFields !== 'boolean') return false
        const from = parentStart + value.startOffset, to = parentStart + value.endOffset
        const name = value.field, instruction = value.instruction
        if (from < cursor || !isDocumentTextBoundary(cached, from) || !isDocumentTextBoundary(cached, to)) return false
        cursor = to
        const absoluteStart = outer.absoluteStart + from, absoluteEnd = outer.absoluteStart + to
        const first = endpoint(absoluteStart), last = endpoint(absoluteEnd)
        if (!first || !last || [first, last].some(paragraph => paragraph.noteReferences.some(reference => reference.startOffset === reference.endOffset
          && (paragraph.absoluteStart + reference.startOffset === absoluteStart || paragraph.absoluteStart + reference.endOffset === absoluteEnd)))) return false
        const existing: DocumentTextFieldRange[] = ranges.filter(range => range.field.id !== outer.field.id && range.absoluteStart === absoluteStart
          && range.absoluteEnd === absoluteEnd && range.field.field.toUpperCase() === name.toUpperCase() && range.field.instruction === instruction)
        if (existing.length > 1 || existing.length && fieldSource(existing[0]!.field).parentFieldId !== parentId) return false
        const previous = existing[0]?.field, id = previous?.id ?? documentId('field')
        const children = value.nestedFields ?? []
        if (!Array.isArray(children) || value.containsNestedFields === true && !children.length) return false
        const metadata = { ...previous?.metadata, source: { ...fieldSource(previous ?? { id, field: value.field, startOffset: 0, endOffset: 0 }),
          parentFieldId: parentId, nestedInInstruction: false } }
        const field: DocumentTextField = { ...previous, id, field: value.field, instruction: value.instruction, cachedResult: cached.slice(from, to),
          startOffset: absoluteStart - first.absoluteStart, endOffset: absoluteEnd - last.absoluteStart,
          ...(first.block.id === last.block.id ? {} : { endBlockId: last.block.id }),
          locked: previous?.locked ?? value.locked === true, containsNestedFields: children.length > 0, metadata }
        const owner = blocks.get(first.block.id)!
        setDocumentTextFields(owner, [...documentTextFields(owner).filter(current => current.id !== id),
          ...(children.length || documentFieldRetainsNestedFields(field) ? [cleanSource(field, children)] : [field])])
        if (children.length && !walk(children, from, to, id, depth + 1)) return false
      }
      return true
    }
    const nested = fieldSource(outer.field).nestedFields
    if (!walk(nested, 0, cached.length, outer.field.id, 0)) return undefined
    const owner = blocks.get(outer.block.id)!
    setDocumentTextFields(owner, documentTextFields(owner).map(field => field.id === outer.field.id ? cleanSource(field, nested) : field))
  }
  documentTextFieldRanges(candidate)
  return candidate
}
