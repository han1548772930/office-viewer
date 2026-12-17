import { DocHostKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentModelForInspectionBlockHost, resolveDocumentBlockHost, resolveDocumentStoredBlockHost } from '../services/document-block-host'
import { documentNoteDecorationContent } from '../model/document-note-decoration-host'
import { documentEffectiveSectionSetup } from '../services/document-settings'
import { appendDocumentBlocks } from './document-block-layout'
import { createDocumentFlowResult, documentFlowContentFragments } from './document-note-layout-common'
import { arrangeDocumentPages } from './document-page-arrangement'
import { DocumentSectionFlow } from './document-section-flow'
import type { DocumentLayout, LayoutMeasurer } from './document-layout-types'
import { documentShapeLayoutContext } from './document-shape-layout'
import { documentFormCombLayoutContext } from './document-form-comb-layout'
import { documentSectionTabDisplay, documentTocLayoutContext } from '../toc/document-toc-layout-context'
import {appendDocumentGroupImages} from './document-drawing-group-layout'

/**
 * Explicit pages for orphan notes and stored separator stories. The same block
 * kernel lays out their real IDs, but all content remains auxiliary: these
 * pages do not allocate a body reference, page number or header/footer story.
 */
export function layoutDocumentBlockHostInspection(model: DocumentModel, host: DocumentAuxiliaryBlockHost,
  measurer: LayoutMeasurer): DocumentLayout {
  const virtualDecoration = host.kind === DocHostKind.NoteDecoration && host.dormantIndex === undefined && !documentNoteDecorationContent(model, host)
  const view = virtualDecoration ? resolveDocumentBlockHost(model, host) : resolveDocumentStoredBlockHost(model, host)
  const scoped = documentModelForInspectionBlockHost(model, host)
  const setup = documentEffectiveSectionSetup(model, view.sectionId)
  const flow = new DocumentSectionFlow({ ...scoped, page: { ...setup.page },
    sectionSetup: { columnCount: 1, columnGap: 0, columnSeparator: 'none' } })
  const result = createDocumentFlowResult(flow)
  // Bind before entering the synthetic single-section inspection flow.
  const tabs = documentSectionTabDisplay(documentTocLayoutContext(model), view.sectionId)
  appendDocumentBlocks(scoped.blocks, flow, result, measurer, { textDisplay: {
    ...documentShapeLayoutContext(model), combControls: documentFormCombLayoutContext(model), ...tabs,
  } })
  result.auxiliaryContent = documentFlowContentFragments(result, flow, host, view.sectionId, view.sourceHost)
  result.lines = []; result.cells = []; result.images = []; result.dividers = []; result.tableFragments = []
  result.headings = []; result.pageHeaderFooters = []; result.noteDecorations = []
  result.inspectionHost = { ...host }
  arrangeDocumentPages(result)
  appendDocumentGroupImages(result)
  return result
}
