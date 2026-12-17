import { DocHostKind } from '../../../domain/document-kinds'
import { documentBlockHostId } from '../model/document-block-host'
import { documentNoteBlockLabels, documentNoteLabelImageId } from './document-note-image-label'
import { documentImageInstanceKey } from './document-image-layout'
import type { DocumentLayout, LayoutAuxiliaryContent, LayoutNoteDecoration, LayoutRect } from './document-layout-types'

/** ONLYOFFICE SDK 9.4.0, sdkjs/word/sdk-all.js:12700-12707 (web-comp
 * 99dbe255893b82fba46b82b337c571eb7d41f668): bJ/oaa and aH/lF retain note
 * state for each physical page and column. Equal page sets alone are not a
 * fixed point when a reference or source fragment moves between columns. */
export interface DocumentNoteFrameSnapshot { readonly page: number; readonly signature: string }
export type DocumentNoteFrameFootprint = ReadonlyMap<string, readonly DocumentNoteFrameSnapshot[]>
export interface DocumentNoteLayoutGeometry {
  readonly references: ReadonlyMap<string, string>
  readonly notes: DocumentNoteFrameFootprint
}

function number(value: number): number {
  if (!Number.isFinite(value)) throw new RangeError('注释帧几何必须为有限值。')
  return Math.round(value * 1e6) / 1e6
}
const rect = (value: LayoutRect | undefined) => value ? [value.x, value.y, value.width, value.height].map(number) : undefined

function sourceEdges(content: LayoutAuxiliaryContent | LayoutNoteDecoration): unknown[] {
  const first = content.lines.find(line => !line.repeatedHeader)
  let last: typeof first
  for (let index = content.lines.length - 1; index >= 0; index--) {
    const line = content.lines[index]!
    if (!line.repeatedHeader) { last = line; break }
  }
  const edge = (line: typeof first) => line ? [line.target, line.start, line.end] : undefined
  // Equal counts are common for image-only notes and repeated header copies.
  // Keep only physical identity and occupied geometry, never bitmap data.
  const labelsOf = (owner: Parameters<typeof documentNoteBlockLabels>[0]) =>
    owner.noteBodyLabel && documentNoteBlockLabels(owner).map(label => [label.glyph.note?.markerId, rect(label.glyph), number(label.baseline), owner.noteBodyLabel?.clipWidth])
  const images = content.images.map(image => [documentImageInstanceKey(image), image.groupInstanceKey,
    image.listMarkerTarget, rect(image), rect(image.clip), labelsOf(image)])
  const labels = [...content.dividers, ...(content.sourceBreaks ?? [])].flatMap(item => item.noteBodyLabel
    ? [[item.blockId, documentNoteLabelImageId(item), rect(item), rect(item.clip), labelsOf(item)]] : [])
  return [edge(first), edge(last), content.lines.length, content.cells.length, images, labels,
    content.dividers.length, content.tableFragments?.length ?? 0, content.containers?.length ?? 0,
    content.sourceBreaks?.length ?? 0, content.structureFragments?.length ?? 0]
}

/** A compact derived signature per physical fragment; no source text or complete layout is retained. */
export function documentNoteLayoutGeometry(layout: DocumentLayout): DocumentNoteLayoutGeometry {
  const references = new Map<string, string>(), referencePages = new Map<string, number>(), notes = new Map<string, DocumentNoteFrameSnapshot[]>()
  const lines = [...layout.lines, ...(layout.auxiliaryContent ?? []).flatMap(content => content.lines)]
  const reference = (key: string, page: number, data: unknown[]) => {
    if ((referencePages.get(key) ?? Infinity) <= page) return
    referencePages.set(key, page); references.set(key, JSON.stringify(data))
  }
  for (const line of lines.sort((a, b) => a.page - b.page)) {
    if (line.repeatedHeader) continue
    for (const glyph of line.glyphs) if (glyph.note?.role === 'reference') {
      const key = `${glyph.note.noteKind}:${glyph.note.noteId}`
      reference(key, line.page, [line.page, line.host ? documentBlockHostId(line.host) : 'body',
        line.sectionId, line.sectionFragment, line.column, rect(line), line.start, line.end])
    }
  }
  // Full-width story projections carry no ordinary body column; keep that distinction explicit.
  for (const page of layout.pageHeaderFooters) for (const line of [...page.headerLayoutLines, ...page.footerLayoutLines]) {
    for (const glyph of line.glyphs) if (glyph.note?.role === 'reference') {
      reference(`${glyph.note.noteKind}:${glyph.note.noteId}`, page.page, [page.page, 'story', rect(line), line.start, line.end])
    }
  }
  const add = (key: string, page: number, data: unknown[]) => {
    const value = notes.get(key) ?? [], signature = JSON.stringify(data)
    if (!value.some(item => item.page === page && item.signature === signature)) value.push({ page, signature })
    notes.set(key, value)
  }
  for (const content of layout.auxiliaryContent ?? []) if (content.host.kind === DocHostKind.Note) {
    add(`${content.host.noteKind}:${content.host.noteId}`, content.page, ['note', rect(content),
      content.columns?.map(column => [column.index, rect(column), number(column.usedHeight)]),
      content.continuedBefore, content.continuedAfter, sourceEdges(content)])
  }
  for (const decoration of layout.noteDecorations ?? []) if (decoration.sourceNoteId !== undefined) {
    add(`${decoration.noteKind}:${decoration.sourceNoteId}`, decoration.page,
      ['decoration', decoration.kind, rect(decoration), sourceEdges(decoration)])
  }
  for (const items of notes.values()) items.sort((left, right) => left.page - right.page || (left.signature < right.signature ? -1 : left.signature > right.signature ? 1 : 0))
  return { references, notes }
}

export function sameDocumentNoteFrameSet(left: readonly DocumentNoteFrameSnapshot[] | undefined,
  right: readonly DocumentNoteFrameSnapshot[] | undefined): boolean {
  return left === right || !!left && !!right && left.length === right.length
    && left.every((item, index) => item.page === right[index]?.page && item.signature === right[index]?.signature)
}

export function sameDocumentNoteLayoutGeometry(left: DocumentNoteLayoutGeometry, right: DocumentNoteLayoutGeometry): boolean {
  return left.references.size === right.references.size && [...left.references].every(([key, signature]) => right.references.get(key) === signature)
    && left.notes.size === right.notes.size && [...left.notes].every(([key, frames]) => sameDocumentNoteFrameSet(frames, right.notes.get(key)))
}
