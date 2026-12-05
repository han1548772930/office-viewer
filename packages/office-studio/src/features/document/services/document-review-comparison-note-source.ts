import { DOMParser } from '@xmldom/xmldom'
import type { DocumentBlock, DocumentNote } from '../../../domain/model'
import { documentNoteBodyMarkerCollection } from '../model/document-note-body-marker'

const wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const strictWordNamespace = 'http://purl.oclc.org/ooxml/wordprocessingml/main'
const sourceError = () => new Error('注释原生来源或正文标记无法可靠配对，未应用比较。')
const record = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)

/** This small, already retained owner fragment is metadata, not a second
 * Office parser. Ignore only the verified owner ID; retain unknown attributes
 * by namespace so a prefix alias cannot either lose or invent a property. */
function noteOpening(value: unknown, nativeId: number, kind: string): unknown {
  if (typeof value !== 'string' || value.length > 65_536 || /<!DOCTYPE|<!ENTITY/iu.test(value)) throw sourceError()
  const document = new DOMParser({ onError() { throw sourceError() } }).parseFromString(value, 'application/xml')
  const root = document.documentElement
  if (!root || root.localName !== kind || ![wordNamespace, strictWordNamespace].includes(root.namespaceURI ?? '')
    || root.childNodes.length || document.childNodes.length !== 1) throw sourceError()
  const id = root.getAttributeNS(root.namespaceURI!, 'id')
  if (!id || !/^-?\d+$/u.test(id) || Number(id) !== nativeId) throw sourceError()
  const attributes: Array<[string, string, string]> = []
  for (let index = 0; index < root.attributes.length; index++) {
    const attribute = root.attributes.item(index)!
    if (attribute.namespaceURI === 'http://www.w3.org/2000/xmlns/'
      || attribute.namespaceURI === root.namespaceURI && attribute.localName === 'id') continue
    attributes.push([attribute.namespaceURI ?? '', attribute.localName ?? attribute.name, attribute.value])
  }
  attributes.sort((left, right) => JSON.stringify(left).localeCompare(JSON.stringify(right)))
  return { namespace: root.namespaceURI, kind, attributes }
}

function markerLayout(value: unknown): unknown {
  if (value === undefined) return undefined
  if (!record(value) || value.version !== 1 || !Array.isArray(value.occurrenceIds) || value.occurrenceIds.length > 4096
    || value.occurrenceIds.some(id => typeof id !== 'string' || !id.trim())
    || new Set(value.occurrenceIds).size !== value.occurrenceIds.length) throw sourceError()
  const { occurrenceIds, ...rest } = value
  return { ...rest, occurrences: occurrenceIds.length }
}

export function documentComparisonNoteProperties(note: DocumentNote, kind: 'footnote' | 'endnote'): unknown {
  const { id: _id, text: _text, content: _content, referenceBlockId: _block, referenceRunId: _run, metadata, ...rest } = note
  const { officeNoteSource, ...other } = metadata ?? {}
  let source: unknown
  if (officeNoteSource !== undefined) {
    if (!record(officeNoteSource) || officeNoteSource.version !== 1 || typeof officeNoteSource.nativeId !== 'number'
      || !Number.isSafeInteger(officeNoteSource.nativeId) || typeof officeNoteSource.partName !== 'string') throw sourceError()
    const { nativeId, partName: _part, openingXml, bodyMarkerLayout, ...properties } = officeNoteSource
    source = { ...properties, opening: noteOpening(openingXml, nativeId, kind), bodyMarkerLayout: markerLayout(bodyMarkerLayout) }
  }
  return { ...rest, showBodyReference: note.showBodyReference ?? true, metadata: { ...other, officeNoteSource: source } }
}

/** Immutable source IDs identify the original package, not visible marker
 * style. Text intervals pair positions separately, preserving target identity. */
export function documentComparisonNoteBodyMarkers(block: DocumentBlock): unknown {
  const collection = documentNoteBodyMarkerCollection(block)
  if (!collection) return undefined
  return { ...collection, markers: collection.markers.map(({ id: _id, offset: _offset, noteReferenceCount: _rank, source, ...marker }) => {
    const { officeParsedBodyMarkerSource, ...properties } = source
    if (officeParsedBodyMarkerSource !== undefined && (!record(officeParsedBodyMarkerSource)
      || officeParsedBodyMarkerSource.version !== 1 || typeof officeParsedBodyMarkerSource.id !== 'string')) throw sourceError()
    return { ...marker, source: properties }
  }) }
}
