import type { DocumentLayout } from './document-layout-types'

/** Derived append transactions retain existing array/object identities. They
 * never snapshot author models or clone already published glyph geometry. */
export function documentLayoutAppendCheckpoint(layout: DocumentLayout): () => void {
  const restorers: Array<() => void> = []
  const retain = <T>(get: () => T[] | undefined, set: (items: T[] | undefined) => void) => {
    const array = get(), length = array?.length ?? 0
    restorers.push(() => { if (array) array.length = length; set(array) })
  }
  retain(() => layout.lines, value => { layout.lines = value! })
  retain(() => layout.cells, value => { layout.cells = value! })
  retain(() => layout.images, value => { layout.images = value! })
  retain(() => layout.dividers, value => { layout.dividers = value! })
  retain(() => layout.headings, value => { layout.headings = value! })
  retain(() => layout.tableFragments, value => { layout.tableFragments = value })
  retain(() => layout.containers, value => { layout.containers = value })
  retain(() => layout.sourceBreaks, value => { layout.sourceBreaks = value })
  retain(() => layout.structureFragments, value => { layout.structureFragments = value })
  retain(() => layout.noteDecorations, value => { layout.noteDecorations = value })
  retain(() => layout.auxiliaryContent, value => { layout.auxiliaryContent = value })
  retain(() => layout.diagnostics, value => { layout.diagnostics = value })
  return () => { for (const restore of restorers) restore() }
}
