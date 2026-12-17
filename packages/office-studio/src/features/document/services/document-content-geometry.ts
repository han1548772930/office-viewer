import { DocBlockType, DocHostKind, DocNoteKind, documentNotesByKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { documentEditingBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentBlockAncestry, tableForBlock } from '../model/document-model'
import { documentTableGrid } from '../model/document-table-grid'
import { documentTableCellBlocks } from '../model/document-table-continuations'
import { documentTableCellBox, documentTableProjectedColumns } from '../layout/document-table-spacing'
import { isDocumentStructuredBlock } from '../model/document-structural-blocks'
import { documentColumnMetrics, documentColumnWidths, documentDecoratedBlockInsets, documentInsetContentWidth } from '../model/document-structural-geometry'
import type { DocumentStoryKey } from '../model/document-story'
import { sectionStoryLinks } from '../model/document-section-stories'
import { documentNoteReferenceRecords, type DocumentNoteReferenceRecord } from '../notes/document-note-references'
import { effectiveDocumentNoteSettings, documentSectionSuppressesEndnotes } from '../notes/document-note-settings'
import { documentEffectiveSectionSetup } from './document-settings'
import { documentSectionIds, EMPTY_SECTION_HEADER_FOOTER, sectionIdForBlock } from './section-header-footer'

export interface DocumentContentGeometry {
  version: 1
  /** The first limiting nominal host; permission ownership is independent. */
  sectionId: string
  referenceWidth: number
  consumerSectionIds: string[]
}

function contentWidth(model: DocumentModel, sectionId: string): number {
  const page = documentEffectiveSectionSetup(model, sectionId).page
  return page.width - page.marginLeft - page.marginRight
}
function bodyWidth(model: DocumentModel, sectionId: string): number {
  return Math.min(...documentEffectiveSectionSetup(model, sectionId).columns.map(column => column.width))
}
export function documentStoryConsumerSections(model: DocumentModel, sectionId: string, story: DocumentStoryKey): string[] {
  const ids = documentSectionIds(model), owners = new Map<string, string>()
  if (!ids.includes(sectionId)) throw new RangeError('内容区几何所属节不存在。')
  let owner = ids[0]!
  for (const [index, id] of ids.entries()) {
    const stored = model.sectionHeaderFooters?.[id]
    const linked = index > 0 && (!stored || sectionStoryLinks({ ...EMPTY_SECTION_HEADER_FOOTER, ...stored })[story])
    if (!linked) owner = id
    owners.set(id, owner)
  }
  return ids.filter(id => owners.get(id) === owners.get(sectionId))
}
function noteReferenceSections(model: DocumentModel, record: DocumentNoteReferenceRecord,
  records: readonly DocumentNoteReferenceRecord[], seen = new Set<string>()): string[] {
  if (record.host?.kind === DocHostKind.Story) return documentStoryConsumerSections(model, record.host.sectionId, record.host.story)
  if (record.host?.kind !== DocHostKind.Note) return [record.sectionId]
  const host = record.host, key = `${host.noteKind}:${host.noteId}`
  if (seen.has(key)) throw new RangeError('注释内容区几何形成循环引用。')
  seen.add(key)
  const parent = records.find(item => item.kind === host.noteKind && item.note.id === host.noteId)
  return parent ? noteReferenceSections(model, parent, records, seen) : [record.sectionId]
}
function limitingGeometry(entries: readonly { sectionId: string; width: number }[]): DocumentContentGeometry {
  if (!entries.length || entries.some(entry => !Number.isFinite(entry.width) || entry.width <= 0)) throw new RangeError('内容区几何需要正的有限可用宽度。')
  const limiting = entries.reduce((current, next) => next.width < current.width ? next : current)
  return { version: 1, sectionId: limiting.sectionId, referenceWidth: limiting.width,
    consumerSectionIds: [...new Set(entries.map(entry => entry.sectionId))] }
}

/** A shared source has one editable nominal width. Physical layout can use
 * wider frames; choosing its narrowest consumer never freezes a wider peer's
 * auto table into a width that cannot fit the same source elsewhere. */
export function documentHostContentGeometry(model: DocumentModel, host: DocumentAuxiliaryBlockHost): DocumentContentGeometry {
  const ids = documentSectionIds(model)
  if (host.kind === DocHostKind.Story) return limitingGeometry(documentStoryConsumerSections(model, host.sectionId, host.story)
    .map(sectionId => ({ sectionId, width: contentWidth(model, sectionId) })))
  if (host.kind === DocHostKind.NoteDecoration) return limitingGeometry(ids.map(sectionId => ({ sectionId, width: contentWidth(model, sectionId) })))
  const note = documentNotesByKind(model, host.noteKind)?.[host.noteId]
  if (!note) throw new RangeError('注释内容区几何没有对应的真实注释。')
  const records = documentNoteReferenceRecords(model), reference = records.find(item => item.kind === host.noteKind && item.note.id === host.noteId)
  const sections = reference ? noteReferenceSections(model, reference, records) : ['first']
  return limitingGeometry(sections.map(sectionId => {
    const settings = effectiveDocumentNoteSettings(model, host.noteKind, sectionId)
    if (host.noteKind === DocNoteKind.Footnote) {
      const section = documentEffectiveSectionSetup(model, sectionId), width = contentWidth(model, sectionId)
      if (!settings.columnCount) return { sectionId, width: bodyWidth(model, sectionId) }
      const count = settings.columnCount, gap = count === section.columnCount ? section.columnGap : Math.min(48, width / (Math.max(1, count) * 2))
      return { sectionId, width: (width - gap * (count - 1)) / count }
    }
    const destination = settings.position === 'sectEnd'
      ? ids.slice(ids.indexOf(sectionId)).find(id => !documentSectionSuppressesEndnotes(model, id)) ?? ids.at(-1)!
      : ids.at(-1)!
    return { sectionId: destination, width: bodyWidth(model, destination) }
  }))
}

/** Available width at a real block before applying that block's own geometry.
 * Tables, structured columns and decorated insets all narrow the same path. */
export function documentBlockReferenceWidth(model: DocumentModel, blockId: string): number {
  const ancestry = documentBlockAncestry(model, blockId)
  if (!ancestry?.length) throw new RangeError('内容区宽度的目标块不存在。')
  const geometry = model.metadata?.documentEditingContentGeometry
  const scopedWidth = documentEditingBlockHost(model) && geometry && typeof geometry === 'object' && Reflect.get(geometry, 'version') === 1
    ? Reflect.get(geometry, 'referenceWidth') : undefined
  let available = typeof scopedWidth === 'number' && Number.isFinite(scopedWidth) && scopedWidth > 0 ? scopedWidth
    : bodyWidth(model, sectionIdForBlock(model, ancestry[0]!.id))
  for (let depth = 0; depth + 1 < ancestry.length; depth++) {
    const parent = ancestry[depth]!, child = ancestry[depth + 1]!, table = tableForBlock(parent)
    if (table) {
      const grid = documentTableGrid(table), owner = grid.anchors.find(owner => documentTableCellBlocks(owner.cell).some(block => block.id === child.id))
      if (!owner) throw new RangeError('嵌套表格的真实单元格归属不存在。')
      const widths = documentTableProjectedColumns(grid, available)
      const span = widths.slice(owner.column, owner.column + owner.colSpan).reduce((sum, width) => sum + width, 0)
      const { margin } = documentTableCellBox(grid, owner, span)
      available = documentInsetContentWidth(span, margin.left, margin.right)
    } else if (parent.type === DocBlockType.Columns) {
      const index = parent.columns!.columns.findIndex(column => column.blocks.some(block => block.id === child.id))
      if (index < 0) throw new RangeError('独立栏的目标块归属不存在。')
      const dimensions = documentColumnWidths(parent.columns!, available), width = dimensions.widths[index]!, padding = documentColumnMetrics(parent.columns!).horizontalPadding
      available = documentInsetContentWidth(width, padding, padding)
    } else if (isDocumentStructuredBlock(parent)) {
      const inset = documentDecoratedBlockInsets(parent)
      available = documentInsetContentWidth(available, inset.left, inset.right)
    }
  }
  return available
}
