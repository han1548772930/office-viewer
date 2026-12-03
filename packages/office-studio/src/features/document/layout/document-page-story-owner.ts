import type { LayoutPage } from './document-layout-types'

/** A shared physical page has one header/footer owner. Continuous body
 * fragments retain their own sections; the final fragment owns page stories. */
export function documentPageStorySectionId(page: Pick<LayoutPage, 'sectionId'> & Partial<Pick<LayoutPage, 'sections'>>): string {
  return page.sections?.at(-1)?.sectionId ?? page.sectionId
}

export function documentPageStorySectionPageIndex(page: Pick<LayoutPage, 'index' | 'sectionId'> & Partial<Pick<LayoutPage, 'sections'>>, pages: readonly LayoutPage[]): number {
  const id = documentPageStorySectionId(page)
  return pages.filter(previous => previous.index < page.index && !previous.isParityBlank
    && (previous.sectionId === id || previous.sections.some(section => section.sectionId === id))).length
}
