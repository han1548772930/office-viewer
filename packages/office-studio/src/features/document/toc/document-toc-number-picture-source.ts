import type { DocumentModel } from '../../../domain/model'
import { documentFieldNumberPictureItems, type DocumentNumberedItemResolver } from '../model/document-field-number-picture'
import { documentTextFieldParagraphs, documentTextFieldRanges, type DocumentTextField, type DocumentTextFieldRange } from '../model/document-text-fields'
import { documentTocInstructionTokens, documentTocPageReference } from './document-toc-instructions'
import { compareDocumentNoteBoundaries } from '../model/document-note-boundary-edit'
import { documentTocSequenceNumber } from './document-toc-sequence-number'

const record = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}

/** Number pictures refer to the closest preceding real SEQ result in the same
 * body field graph. The cached source of an arbitrary later field is not used. */
export function documentTocNumberPictureSources(model: DocumentModel, field: DocumentTextField): DocumentTextFieldRange[] {
  // App-created Arabic results can precede their generated PAGEREF code. They
  // have no number-picture dependencies; native nonempty codes stay strict.
  if (!field.instruction?.trim()) return []
  const reference = documentTocPageReference(field)
  if (reference.reason) throw new RangeError(reference.reason)
  if (reference.numberPicture === undefined) return []
  const names = documentFieldNumberPictureItems(reference.numberPicture, field.language)
  if (!names.length) return []
  const ranges = documentTextFieldRanges(model), origin = ranges.find(range => range.field.id === field.id)
  if (!origin) throw new RangeError('数字图片格式的页码字段已不存在。')
  return names.map(name => {
    const candidate = ranges.filter(range => compareDocumentNoteBoundaries(range.absoluteEnd, range.endNoteReferenceCount, origin.absoluteStart, origin.startNoteReferenceCount) <= 0
      && range.field.field.toUpperCase() === 'SEQ' && record(range.field.metadata?.source).nestedInInstruction !== true
      && documentTocInstructionTokens(range.field.instruction ?? '')?.[1]?.toLocaleLowerCase('en-US') === name.toLocaleLowerCase('en-US'))
      .sort((a, b) => compareDocumentNoteBoundaries(b.absoluteStart, b.startNoteReferenceCount, a.absoluteStart, a.startNoteReferenceCount))[0]
    if (!candidate) throw new RangeError(`数字图片格式引用的编号项目 ${name} 尚未映射。`)
    return candidate
  })
}
export function documentTocNumberPictureResolver(model: DocumentModel, field: DocumentTextField | undefined): DocumentNumberedItemResolver | undefined {
  if (!field) return undefined
  const sources = documentTocNumberPictureSources(model, field)
  if (!sources.length) return undefined
  const paragraphs = documentTextFieldParagraphs(model)
  const values = new Map(sources.map(source => {
    const name = documentTocInstructionTokens(source.field.instruction ?? '')![1]!
    const result = paragraphs.filter(paragraph => paragraph.absoluteStart >= source.startParagraph.absoluteStart
      && paragraph.absoluteStart <= source.endParagraph.absoluteStart).map(paragraph => paragraph.text.slice(
      paragraph.block.id === source.block.id ? source.field.startOffset : 0,
      paragraph.block.id === source.endParagraph.block.id ? source.field.endOffset : undefined)).join('\n')
    return [name.toLocaleLowerCase('en-US'), documentTocSequenceNumber(source.field, result)] as const
  }))
  return name => values.get(name.toLocaleLowerCase('en-US'))
}
