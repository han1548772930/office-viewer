import type { DocumentModel } from '../../../domain/model'
import type { DocumentNoteLabel } from '../notes/document-note-numbering'
import { documentEffectiveSectionSetup } from '../services/document-settings'
import type { LayoutPage } from './document-layout-types'
import type { DocumentFlowPageFrame } from './document-section-flow'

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
