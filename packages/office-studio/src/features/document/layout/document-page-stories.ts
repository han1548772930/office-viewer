import type { DocumentModel, DocumentPageField } from '../../../domain/model'
import { sliceRuns } from '../model/document-model'
import { renderSectionStory, resolveSectionHeaderFooter } from '../services/section-header-footer'
import type { EffectiveDocumentSectionSetup } from '../services/document-settings'
import { documentStoryDisplay } from '../services/story-rendering'
import type { DocumentTextLayoutDisplay, LayoutMeasurer, LayoutPage, LayoutPageHeaderFooter, LayoutStoryLine } from './document-layout-types'
import { documentSectionTabDisplay, documentTocLayoutContext } from '../toc/document-toc-layout-context'
import { documentParagraphTextTabs } from './document-paragraph-layout'
import { documentParagraphDirection } from './document-bidi-line'
import { documentPhysicalLineHeight, positionLine, wrapRuns } from './document-text-layout'
import { layoutDocumentAuxiliaryBlocks } from './document-auxiliary-layout'
import { documentPageStorySectionId, documentPageStorySectionPageIndex } from './document-page-story-owner'
import { documentParagraphSpacingInput, resolveDocumentParagraphSpacing } from './document-paragraph-spacing'
import { documentUsesTraditionalPagination } from '../model/document-paragraph-pagination'

export function layoutDocumentPageStories(model: DocumentModel, pages: readonly LayoutPage[], settings: ReadonlyMap<string, EffectiveDocumentSectionSetup>, measurer: LayoutMeasurer,
  noteDisplay?: DocumentTextLayoutDisplay): LayoutPageHeaderFooter[] {
  const baseDisplay = noteDisplay?.tocDefaultTabStop !== undefined ? noteDisplay : { ...documentTocLayoutContext(model), ...noteDisplay }
  return pages.map(page => {
    const sectionId = documentPageStorySectionId(page), section = resolveSectionHeaderFooter(model, sectionId), setup = settings.get(sectionId)!
    const firstPage = section.differentFirstPage && documentPageStorySectionPageIndex(page, pages) === 0
    const evenPage = section.differentOddEven && page.pageNumber % 2 === 0
    const headerStory: DocumentPageField['story'] = firstPage ? 'firstPageHeader' : evenPage ? 'evenPageHeader' : 'header'
    const footerStory: DocumentPageField['story'] = firstPage ? 'firstPageFooter' : evenPage ? 'evenPageFooter' : 'footer'
    const headerTop = page.y + setup.marginHeader, footerBottom = page.y + page.height - setup.marginFooter
    const base = { page: page.index, sectionId, pageNumber: page.pageNumber, pageNumberStart: page.pageNumberStart,
      isParityBlank: page.isParityBlank, headerStory, footerStory, x: page.content.x, y: page.y + 6, width: page.content.width,
      height: Math.max(0, page.content.y - page.y - 12), headerTop, footerBottom }
    if (page.isParityBlank) return { ...base, header: '', footer: '', headerLines: [], footerLines: [], headerLayoutLines: [], footerLayoutLines: [] }
    const localDisplay = documentSectionTabDisplay(baseDisplay, sectionId)
    const storyLines = (story: DocumentPageField['story'], top: number, bottom = false): LayoutStoryLine[] => {
      const display = documentStoryDisplay(section, story, page.pageNumber, pages.length, model)
      const output: LayoutStoryLine[] = []
      const spacingParagraphs = display.paragraphs.map(paragraph => documentParagraphSpacingInput(paragraph))
      let cursor = 0
      for (const [paragraphIndex, paragraph] of display.paragraphs.entries()) {
        const style = paragraph.style, runs = sliceRuns(display.runs, paragraph.start, paragraph.end, true)
        const spacing = resolveDocumentParagraphSpacing(spacingParagraphs[paragraphIndex]!, spacingParagraphs[paragraphIndex - 1],
          spacingParagraphs[paragraphIndex + 1], { collapse: documentUsesTraditionalPagination(model), hostStart: paragraphIndex === 0 })
        if (!runs.length) runs.push(paragraph.emptyRun)
        const left = style.indentStart ?? style.indent * 24, right = style.indentEnd ?? 0
        const first = (style.indentFirstLine ?? 0) - (style.hanging ?? 0)
        const available = (index: number) => Math.max(1, page.content.width - left - right - (index === 0 ? first : 0))
        cursor += spacing.spaceBefore
        // Tabs measure the expanded field result. Only the final glyphs are mapped
        // back to the story buffer where the whole field occupies one position.
        const block = { id: `${sectionId}:${story}:${paragraphIndex}`, type: 'paragraph' as const, level: 0,
          runs, style, metadata: paragraph.metadata ?? {} }
        const tabs = documentParagraphTextTabs(block, localDisplay)
        const wrapped = wrapRuns(runs, available, measurer, style.wordWrap === true, 12, undefined, localDisplay, {
          gridMetrics: style.snapToGrid === false ? undefined : localDisplay.gridMetrics,
          direction: documentParagraphDirection(block), paragraphTabGrid: tabs?.grid, paragraphTabOffsets: tabs?.offsets,
          positionedTabFrame: { width: page.content.width, indentStart: left, indentEnd: right },
          tabOriginPx: index => tabs?.grid.direction === 'rtl' ? right : left + (index === 0 ? first : 0),
        })
        wrapped.forEach((raw, index) => {
          const height = documentPhysicalLineHeight(wrapped, index, index, 0, style, localDisplay)
          const line = positionLine(raw, { blockId: '' }, page.content.x + left + (index === 0 ? first : 0), cursor,
            available(index), height, page.index, style.align, index < wrapped.length - 1)
          line.glyphs = line.glyphs.map(glyph => {
            const range = display.inputRange(paragraph.start + glyph.offset, paragraph.start + glyph.end)
            return { ...glyph, offset: range.start, end: range.end }
          })
          const range = raw.glyphs.length ? display.inputRange(paragraph.start + raw.start, paragraph.start + raw.end)
            : raw.start > 0 ? display.inputRange(paragraph.start + raw.start, paragraph.start + raw.start)
              : { start: paragraph.bufferStart, end: paragraph.start === paragraph.end ? paragraph.bufferEnd : paragraph.bufferStart }
          output.push({ ...line, start: range.start, end: range.end })
          cursor += height
        })
        cursor += spacing.spaceAfter
      }
      const shift = bottom ? top - cursor : top
      return output.map(line => ({ ...line, y: line.y + shift, baseline: line.baseline + shift,
        glyphs: line.glyphs.map(glyph => ({ ...glyph, y: glyph.y + shift })) }))
    }
    const headerBlockLayout = section.storyContent?.[headerStory]?.blocks !== undefined ? layoutDocumentAuxiliaryBlocks(model, { kind: 'story', sectionId, story: headerStory },
      { x: page.content.x, y: headerTop, width: page.content.width, height: Math.max(1, page.height - setup.marginHeader - setup.marginFooter) }, page.index, page.pageNumber, pages.length, measurer, false, baseDisplay) : undefined
    const footerBlockLayout = section.storyContent?.[footerStory]?.blocks !== undefined ? layoutDocumentAuxiliaryBlocks(model, { kind: 'story', sectionId, story: footerStory },
      { x: page.content.x, y: page.y + setup.marginHeader, width: page.content.width, height: Math.max(1, page.height - setup.marginHeader - setup.marginFooter) }, page.index, page.pageNumber, pages.length, measurer, true, baseDisplay) : undefined
    const headerLayoutLines = headerBlockLayout?.lines ?? storyLines(headerStory, headerTop), footerLayoutLines = footerBlockLayout?.lines ?? storyLines(footerStory, footerBottom, true)
    return { ...base, header: renderSectionStory(section, headerStory, page.pageNumber, pages.length), footer: renderSectionStory(section, footerStory, page.pageNumber, pages.length),
      headerLines: headerLayoutLines.map(line => line.glyphs.map(glyph => glyph.text).join('')),
      footerLines: footerLayoutLines.map(line => line.glyphs.map(glyph => glyph.text).join('')), headerLayoutLines, footerLayoutLines,
      ...(headerBlockLayout ? { headerBlockLayout } : {}), ...(footerBlockLayout ? { footerBlockLayout } : {}) }
  })
}
