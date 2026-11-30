import { isDocumentTextBoundary } from './document-story'
import { assertDocumentNoteReferenceBoundaryRank, type DocumentNoteReferenceOffset } from './document-note-boundary'
import { compareDocumentNoteBoundaries } from './document-note-boundary-edit'

export interface DocumentFieldInstructionAnchor {
  blockId: string
  offset: number
  noteReferenceCount: number
}

interface DocumentFieldInstructionPart extends DocumentFieldInstructionAnchor { xml: string }

export interface DocumentFieldInstructionPacket {
  version: 1
  begin: DocumentFieldInstructionAnchor
  parts: DocumentFieldInstructionPart[]
  hasSeparator: boolean
}

interface InstructionParagraph {
  text: string
  absoluteStart: number
  absoluteEnd: number
  noteReferences: readonly DocumentNoteReferenceOffset[]
}

const object = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value)
const coordinate = (value: unknown): value is number => typeof value === 'number' && Number.isSafeInteger(value) && value >= 0

function readAnchor(value: unknown): DocumentFieldInstructionAnchor {
  if (!object(value) || typeof value.blockId !== 'string' || !value.blockId.trim()
    || !coordinate(value.offset) || !coordinate(value.noteReferenceCount)) throw new TypeError('原生字段指令锚点无效。')
  return { blockId: value.blockId, offset: value.offset, noteReferenceCount: value.noteReferenceCount }
}

export function documentFieldInstructionPacket(metadata: Record<string, unknown> | undefined): DocumentFieldInstructionPacket | undefined {
  const source = metadata?.source
  const raw = object(source) ? source.instructionPacket : undefined
  if (raw === undefined) return undefined
  if (!object(raw) || raw.version !== 1 || typeof raw.hasSeparator !== 'boolean' || !Array.isArray(raw.parts) || !raw.parts.length || raw.parts.length > 100_000) {
    throw new TypeError('原生字段指令的版本或内容无效。')
  }
  return { version: 1, begin: readAnchor(raw.begin), hasSeparator: raw.hasSeparator,
    parts: raw.parts.map(value => {
      const anchor = readAnchor(value)
      if (!object(value) || typeof value.xml !== 'string' || !value.xml.trim()) throw new TypeError('原生字段指令 XML 无效。')
      return { ...anchor, xml: value.xml }
    }),
  }
}

export function mapDocumentFieldInstructionPacket(packet: DocumentFieldInstructionPacket,
  map: (value: DocumentFieldInstructionAnchor) => DocumentFieldInstructionAnchor): DocumentFieldInstructionPacket {
  return { ...packet, begin: map(packet.begin), parts: packet.parts.map(part => ({ ...map(part), xml: part.xml })) }
}

export function withDocumentFieldInstructionPacket(metadata: Record<string, unknown> | undefined, packet: DocumentFieldInstructionPacket): Record<string, unknown> {
  const source = metadata?.source
  return { ...metadata, source: { ...(object(source) ? source : {}), instructionPacket: packet } }
}

/** The literal instruction can span paragraph marks and carries no editable
 * content between its begin delimiter and the visible result. */
export function validateDocumentFieldInstructionRange(packet: DocumentFieldInstructionPacket, result: DocumentFieldInstructionAnchor,
  paragraphs: ReadonlyMap<string, InstructionParagraph>, ordered: readonly InstructionParagraph[]): void {
  const compare = (left: DocumentFieldInstructionAnchor, leftParagraph: InstructionParagraph, right: DocumentFieldInstructionAnchor, rightParagraph: InstructionParagraph) =>
    compareDocumentNoteBoundaries(leftParagraph.absoluteStart + left.offset, left.noteReferenceCount,
      rightParagraph.absoluteStart + right.offset, right.noteReferenceCount)
  const resolve = (anchor: DocumentFieldInstructionAnchor): InstructionParagraph => {
    const paragraph = paragraphs.get(anchor.blockId)
    if (!paragraph || !isDocumentTextBoundary(paragraph.text, anchor.offset)) throw new RangeError('原生字段指令超出当前内容范围。')
    assertDocumentNoteReferenceBoundaryRank(paragraph.noteReferences, anchor.offset, anchor.noteReferenceCount)
    return paragraph
  }
  const begin = resolve(packet.begin), end = resolve(result)
  let previous = packet.begin, previousParagraph = begin
  for (const part of [...packet.parts, result]) {
    const paragraph = resolve(part)
    if (compare(previous, previousParagraph, part, paragraph) > 0) throw new RangeError('原生字段指令的锚点顺序无效。')
    previous = part; previousParagraph = paragraph
  }
  if (begin === end) {
    if (compare(packet.begin, begin, result, end) !== 0) throw new RangeError('原生字段指令范围包含可见内容。')
    return
  }
  const first = ordered.indexOf(begin), last = ordered.indexOf(end)
  if (packet.begin.offset !== begin.text.length || result.offset !== 0 || packet.begin.noteReferenceCount !== begin.noteReferences.length
    || result.noteReferenceCount !== 0 || ordered.slice(first + 1, last).some(paragraph => paragraph.text.length || paragraph.noteReferences.length)) {
    throw new RangeError('跨段原生字段指令范围包含可见内容。')
  }
}
