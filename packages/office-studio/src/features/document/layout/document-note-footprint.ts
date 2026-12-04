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
  for (const content of layout.auxiliaryContent ?? []) if (content.host.kind === 'note')
    add(`${content.host.noteKind}:${content.host.noteId}`, content.page)
  for (const content of layout.noteDecorations ?? []) if (content.sourceNoteId !== undefined)
    add(`${content.noteKind}:${content.sourceNoteId}`, content.page)
  return new Map([...pages].map(([key, occupied]) => [key, [...occupied].sort((a, b) => a - b)]))
}

export function sameDocumentNoteFootprint(left: ReadonlyMap<string, readonly number[]>, right: ReadonlyMap<string, readonly number[]>): boolean {
  return left.size === right.size && [...left].every(([key, pages]) => {
    const other = right.get(key)
    return other !== undefined && pages.length === other.length && pages.every((page, index) => page === other[index])
  })
}
