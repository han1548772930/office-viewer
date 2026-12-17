import { DocNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentNoteLabel } from '../notes/document-note-numbering'
import { documentEffectiveSectionSetup } from '../services/document-settings'
import type { DocumentLayout, LayoutPage } from './document-layout-types'
import type { DocumentFlowPageFrame, DocumentSectionFlow } from './document-section-flow'

export interface DocumentFootnoteReferenceFrame { label: DocumentNoteLabel; page: number; column?: number }

/** Keep only physical body columns. A sibling block or table cell still has
 * its parent flow's column, whereas an auxiliary story has its own numbering. */
export function documentFootnoteReferenceColumns(layout: DocumentLayout): ReadonlyMap<string, { page: number; column: number }> {
  const result = new Map<string, { page: number; column: number }>()
  for (const line of layout.lines) {
    if (line.repeatedHeader || line.host || line.column === undefined) continue
    for (const { note } of line.glyphs) if (note?.noteKind === DocNoteKind.Footnote && note.role === 'reference' && !result.has(note.noteId)) {
      result.set(note.noteId, { page: line.page, column: line.column })
    }
  }
  return result
}

/** SDK oaa receives the body page and column. Respect that lower bound when
 * the author ties note columns to the section. A preceding note may already
 * have consumed this destination, so the stream only moves forward. */
export function advanceToDocumentFootnoteReference(flow: DocumentSectionFlow, reference: DocumentFootnoteReferenceFrame): void {
  if (reference.label.settings.columnCount !== 0 || reference.page !== flow.page.index || reference.column === undefined) return
  while (flow.column.index < reference.column && flow.column.index + 1 < flow.section.columns.length) flow.nextColumn()
}

/** ONLYOFFICE Word SDK 9.4.0, sdkjs/word/sdk-all.js:12700-12702
 * (onlyoffice-web-comp 99dbe255893b82fba46b82b337c571eb7d41f668): opening footnote
 * columns use the active section. Here a continuous section can own the reference
 * while the physical page still carries the preceding section's page settings. */
export function documentFootnoteFrameColumns(model: DocumentModel, label: DocumentNoteLabel, page: LayoutPage,
  referencePage: number): Pick<DocumentFlowPageFrame, 'columnCount' | 'columnGap' | 'columnProperties'> {
  const inherited = label.settings.columnCount === 0, sourceSection = label.reference.sectionId
  const sectionId = page.index === referencePage && page.sections.some(section => section.sectionId === sourceSection)
    ? sourceSection : page.sectionId
  const settings = documentEffectiveSectionSetup(model, sectionId)
  const count = Math.max(1, inherited ? settings.columnCount : label.settings.columnCount)
  const gap = count === settings.columnCount ? settings.columnGap : Math.min(48, page.content.width / (count * 2))
  return { columnCount: count, columnGap: gap, ...(inherited ? { columnProperties: settings.columns } : {}) }
}
