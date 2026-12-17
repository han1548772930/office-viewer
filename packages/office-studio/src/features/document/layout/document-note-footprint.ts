import { DocHostKind, DocNoteKind } from '../../../domain/document-kinds'
import type { DocumentNoteLabel } from '../notes/document-note-numbering'
import type { DocumentLayout } from './document-layout-types'

/** Derived physical occupancy, including decoration-only continuation pages.
 * ONLYOFFICE Word SDK 9.4.0 build 129, sdkjs/word/sdk-all.js (bJ/oaa,
 * per-column kc/rRa and separator snapshots), fixed web-comp commit
 * 99dbe255893b82fba46b82b337c571eb7d41f668: continuation capacity belongs to
 * the source note even after its reference's page. This is an independent
 * adaptation to our existing story layouts, not a second paging engine. */
export function documentNoteFootprint(layout: Pick<DocumentLayout, 'auxiliaryContent' | 'noteDecorations'>): Map<string, readonly number[]> {
  const pages = new Map<string, Set<number>>()
  const add = (key: string, page: number) => {
    const occupied = pages.get(key) ?? new Set<number>()
    occupied.add(page); pages.set(key, occupied)
  }
  for (const content of layout.auxiliaryContent ?? []) if (content.host.kind === DocHostKind.Note)
    add(`${content.host.noteKind}:${content.host.noteId}`, content.page)
  for (const content of layout.noteDecorations ?? []) if (content.sourceNoteId !== undefined)
    add(`${content.noteKind}:${content.sourceNoteId}`, content.page)
  return new Map([...pages].map(([key, occupied]) => [key, [...occupied].sort((a, b) => a - b)]))
}

export type DocumentFootnoteBoundaries = ReadonlyMap<number, ReadonlySet<string>>
/** Ordinary inherited footnote columns can reserve different body capacities on one page. */
export interface DocumentFootnoteColumnReservation { readonly sectionId: string; readonly heights: readonly number[] }
export type DocumentFootnoteColumnReservations = ReadonlyMap<number, DocumentFootnoteColumnReservation>
export interface DocumentFootnoteColumnDecorationState { readonly separator: 'separator' | 'continuationSeparator'; readonly notice: boolean }
export type DocumentFootnoteColumnDecorationStates = ReadonlyMap<number, ReadonlyMap<number, DocumentFootnoteColumnDecorationState>>
export function sameDocumentFootnoteColumnDecorations(left: DocumentFootnoteColumnDecorationStates, right: DocumentFootnoteColumnDecorationStates): boolean {
  return left.size === right.size && [...left].every(([page, columns]) => {
    const other = right.get(page)
    return !!other && columns.size === other.size && [...columns].every(([index, value]) => {
      const candidate = other.get(index)
      return !!candidate && value.separator === candidate.separator && value.notice === candidate.notice
    })
  })
}

export function sameDocumentFootnoteColumnReservations(left: DocumentFootnoteColumnReservations, right: DocumentFootnoteColumnReservations): boolean {
  return left.size === right.size && [...left].every(([page, value]) => {
    const other = right.get(page)
    return other?.sectionId === value.sectionId && value.heights.length === other.heights.length
      && value.heights.every((height, index) => Math.abs(height - other.heights[index]!) <= 1e-6)
  })
}

export function sameDocumentFootnoteBoundarySet(left?: ReadonlySet<string>, right?: ReadonlySet<string>): boolean {
  return left === right || !!left && !!right && left.size === right.size && [...left].every(id => right.has(id))
}

export function sameDocumentFootnoteBoundaries(left: DocumentFootnoteBoundaries, right: DocumentFootnoteBoundaries): boolean {
  return left.size === right.size && [...left].every(([page, ids]) => sameDocumentFootnoteBoundarySet(ids, right.get(page)))
}

export interface DocumentFootnoteSectionCapacity {
  readonly continuation: boolean
  readonly referenceSections: ReadonlySet<string>
  readonly sharedBoundaries?: ReadonlySet<string>
}

/** A physical reservation alone cannot tell whether the body has reached the
 * note that owns it. A reference in a later section of the same page cannot
 * drive an earlier boundary; an incoming continuation is already there. */
export function documentFootnoteSectionCapacity(footprint: ReadonlyMap<string, readonly number[]>,
  labels: ReadonlyMap<string, DocumentNoteLabel>, references: ReadonlyMap<string, number>, reservations: ReadonlyMap<number, number>,
  sharedBoundaries: DocumentFootnoteBoundaries
): Map<number, DocumentFootnoteSectionCapacity> {
  const result = new Map<number, { continuation: boolean; referenceSections: Set<string>; sharedBoundaries?: ReadonlySet<string> }>()
  for (const [key, pages] of footprint) {
    const label = labels.get(key), referencePage = references.get(key)
    if (label?.reference.kind !== DocNoteKind.Footnote || referencePage === undefined) continue
    for (const page of pages) {
      if (page < referencePage || (reservations.get(page) ?? 0) <= 1e-6) continue
      const capacity = result.get(page) ?? { continuation: false, referenceSections: new Set<string>(), sharedBoundaries: sharedBoundaries.get(page) }
      if (page > referencePage) capacity.continuation = true
      else capacity.referenceSections.add(label.reference.sectionId)
      result.set(page, capacity)
    }
  }
  return result
}

export function sameDocumentNoteFootprint(left: ReadonlyMap<string, readonly number[]>, right: ReadonlyMap<string, readonly number[]>): boolean {
  return left.size === right.size && [...left].every(([key, pages]) => {
    const other = right.get(key)
    return other !== undefined && pages.length === other.length && pages.every((page, index) => page === other[index])
  })
}
