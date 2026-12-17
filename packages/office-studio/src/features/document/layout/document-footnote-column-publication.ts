import { DocHostKind } from '../../../domain/document-kinds'
import type { DocumentNoteLabel } from '../notes/document-note-numbering'
import type { DocumentFootnoteLayoutResult } from './document-footnote-layout'
import { positionDocumentNoteDecoration, translateDocumentNoteContent, translateDocumentNoteDecoration, type DocumentNoteDecorationLayout } from './document-note-layout-common'
import type { DocumentLayout, LayoutAuxiliaryContent, LayoutNoteDecoration, LayoutPage } from './document-layout-types'

/** A paginated decoration can occupy a column without any note text. Include
 * that column in reservation and source ownership, then position each inherited
 * band against its own body column. Explicit note columns share a body reserve. */
export function publishDocumentFootnoteStoryColumns(page: LayoutPage, local: LayoutPage, content: readonly LayoutAuxiliaryContent[],
  decorations: readonly LayoutNoteDecoration[], minimumBody: number, first: DocumentNoteLabel,
  labels: ReadonlyMap<string, DocumentNoteLabel>, result: DocumentLayout, output: DocumentFootnoteLayoutResult): boolean {
  const body = page.sections[0], notes = local.sections[0]
  if (local.sections.length !== 1 || !body || !notes || notes.columns.length < 2) return false
  const inherited = first.settings.columnCount === 0 && page.sections.length === 1 && body.columns.length === notes.columns.length
    && body.columns.every((column, index) => Math.abs(column.x - notes.columns[index]!.x) <= 1e-6 && Math.abs(column.width - notes.columns[index]!.width) <= 1e-6)
    && content.every(fragment => fragment.host.kind === DocHostKind.Note && labels.get(`footnote:${fragment.host.noteId}`)?.settings.columnCount === 0)
  const bodyBottom = Math.max(page.content.y, ...page.sections.map(section => section.y + section.usedHeight)), heights = notes.columns.map(() => 0)
  const states = new Map<number, { separator: 'separator' | 'continuationSeparator'; notice: boolean }>()
  for (const column of notes.columns) {
    const fragments = content.filter(fragment => fragment.columns?.[0]?.index === column.index)
    const adornments = decorations.filter(fragment => Math.abs(fragment.x - column.x) <= 1e-6 && Math.abs(fragment.width - column.width) <= 1e-6)
    if (!fragments.length && !adornments.length) continue
    const reservation = Math.max(0, Math.min(page.content.height - minimumBody, column.usedHeight))
    heights[column.index] = reservation
    const leading = fragments[0], sourceNoteId = leading?.host.kind === DocHostKind.Note ? leading.host.noteId : adornments[0]?.sourceNoteId
    const label = labels.get(`footnote:${sourceNoteId}`) ?? first, bodyColumn = inherited ? body.columns[column.index] : undefined
    const bottomTop = page.content.y + page.content.height - reservation
    const textBottom = bodyColumn ? bodyColumn.y + bodyColumn.usedHeight : bodyBottom
    const top = label.settings.position === 'beneathText' ? Math.min(textBottom, bottomTop) : bottomTop
    const bounds = { x: column.x, y: top, width: column.width, height: reservation }, dy = top - column.y
    result.auxiliaryContent!.push(...fragments.map(fragment => translateDocumentNoteContent(fragment, dy, bounds)))
    result.noteDecorations!.push(...adornments.map(fragment => translateDocumentNoteDecoration(fragment, dy, bounds)))
    const separator = adornments.find(fragment => fragment.kind !== 'continuationNotice')?.kind
    states.set(column.index, { separator: separator === 'separator' ? 'separator' : 'continuationSeparator',
      notice: adornments.some(fragment => fragment.kind === 'continuationNotice') })
    if (column.usedHeight > reservation + 1e-6) {
      result.diagnostics ??= []
      result.diagnostics.push({ code: 'DOCUMENT_NOTE_OVERSIZE', noteKind: 'footnote', noteId: sourceNoteId,
        message: '脚注栏故事中有不可分内容超过物理栏容量，原始内容和排版对象完整保留。' })
    }
  }
  output.reservations.set(page.index, Math.max(0, ...heights))
  if (inherited) {
    output.columnReservations ??= new Map()
    output.columnReservations.set(page.index, { sectionId: body.sectionId, heights })
  }
  output.columnDecorationStates ??= new Map()
  output.columnDecorationStates.set(page.index, states)
  return true
}

/** Ordinary note columns place their own separators and bottom note band.
 * Oversized decoration stories retain the separate column-aware story paginator. */
export function publishDocumentFootnoteColumns(page: LayoutPage, local: LayoutPage, content: readonly LayoutAuxiliaryContent[],
  minimumBody: number, first: DocumentNoteLabel, labels: ReadonlyMap<string, DocumentNoteLabel>,
  decorations: DocumentNoteDecorationLayout, result: DocumentLayout, output: DocumentFootnoteLayoutResult): boolean {
  const body = page.sections[0], notes = local.sections[0]
  if (local.sections.length !== 1 || !body || !notes || notes.columns.length < 2) return false
  const inherited = first.settings.columnCount === 0 && page.sections.length === 1 && body.columns.length === notes.columns.length
    && body.columns.every((column, index) => Math.abs(column.x - notes.columns[index]!.x) <= 1e-6 && Math.abs(column.width - notes.columns[index]!.width) <= 1e-6)
    && content.every(fragment => fragment.host.kind === DocHostKind.Note && labels.get(`footnote:${fragment.host.noteId}`)?.settings.columnCount === 0)
  const heights = notes.columns.map(() => 0)
  const states = new Map<number, { separator: 'separator' | 'continuationSeparator'; notice: boolean }>()
  const bodyBottom = Math.max(page.content.y, ...page.sections.map(section => section.y + section.usedHeight))
  for (const column of notes.columns) {
    const fragments = content.filter(fragment => fragment.columns?.[0]?.index === column.index)
    if (!fragments.length) continue
    const leading = fragments[0]!, trailing = fragments.at(-1)!, kind = leading.continuedBefore ? 'continuationSeparator' : 'separator'
    const separator = decorations.measure('footnote', kind, column.width, page.sectionId)
    const notice = trailing.continuedAfter ? decorations.measure('footnote', 'continuationNotice', column.width, page.sectionId) : undefined
    const used = notes.columns[column.index]!.usedHeight, prefix = separator?.height ?? 0, suffix = notice?.height ?? 0
    const total = prefix + used + suffix, reservation = Math.max(0, Math.min(page.content.height - minimumBody, total))
    heights[column.index] = reservation
    states.set(column.index, { separator: kind, notice: trailing.continuedAfter === true })
    if (trailing.continuedAfter) output.noticePages.add(page.index)
    if (!output.separatorKinds.has(page.index)) output.separatorKinds.set(page.index, kind)
    const label = labels.get(`footnote:${leading.host.kind === DocHostKind.Note ? leading.host.noteId : ''}`) ?? first
    const bottomTop = page.content.y + page.content.height - reservation
    const columnBody = inherited ? body.columns[column.index]! : undefined
    const textBottom = columnBody ? columnBody.y + columnBody.usedHeight : bodyBottom
    const top = (label.settings.position === 'beneathText' ? Math.min(textBottom, bottomTop) : bottomTop) + prefix
    const bounds = { x: column.x, y: top, width: column.width, height: Math.max(0, reservation - prefix - suffix) }
    for (const fragment of fragments) result.auxiliaryContent!.push(translateDocumentNoteContent(fragment, top - notes.columns[column.index]!.y, bounds))
    const sourceNoteId = leading.host.kind === DocHostKind.Note ? leading.host.noteId : undefined
    if (separator) result.noteDecorations!.push(positionDocumentNoteDecoration({ ...separator, sourceNoteId }, page, column.x, top - prefix))
    if (notice) result.noteDecorations!.push(positionDocumentNoteDecoration({ ...notice,
      sourceNoteId: trailing.host.kind === DocHostKind.Note ? trailing.host.noteId : undefined }, page, column.x, top + bounds.height))
    if (total > reservation + 1e-6) {
      result.diagnostics ??= []
      result.diagnostics.push({ code: 'DOCUMENT_NOTE_OVERSIZE', noteKind: 'footnote', noteId: sourceNoteId,
        message: '脚注栏中的不可分内容超出当前物理栏容量，原始内容完整保留。' })
    }
  }
  output.reservations.set(page.index, Math.max(0, ...heights))
  if (inherited) {
    output.columnReservations ??= new Map()
    output.columnReservations.set(page.index, { sectionId: body.sectionId, heights })
  }
  output.columnDecorationStates ??= new Map()
  output.columnDecorationStates.set(page.index, states)
  return true
}
