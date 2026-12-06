import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { documentEditingBlockHost, documentStoredBlockHosts, sameDocumentBlockHost } from './document-block-host'
import { documentId, findDocumentBlock, tableForBlock, type DocumentTableStyle } from './document-model'
import type { DocumentRevisionActor } from './document-revisions'

export interface DocumentTableFormatRevision {
  id: string
  kind: 'formatting'
  tableId: string
  author: string
  authorId?: string
  sourceAuthorId?: string
  date?: string
  before: DocumentTableStyle
}

export function documentTableFormatRevisionOwner(model: DocumentModel, tableId: string) {
  for (const { host, blocks } of [{ host: documentEditingBlockHost(model), blocks: model.blocks }, ...documentStoredBlockHosts(model)]) {
    const block = findDocumentBlock({ blocks }, tableId), table = block && tableForBlock(block)
    if (block && table) return { block, table, host }
  }
}

export const documentTableRevisionStyleFields = ['align', 'indent', 'layout', 'cellMargin', 'borders', 'fill', 'background',
  'positioning', 'offsetY', 'nativeProperties'] as const

function format(style: DocumentTableStyle | undefined): DocumentTableStyle {
  return Object.fromEntries(documentTableRevisionStyleFields.flatMap(key => style?.[key] === undefined ? [] : [[key, style[key]]]))
}

export function documentTableFormatSnapshot(style: DocumentTableStyle | undefined): DocumentTableStyle {
  return cloneModel(format(style))
}

export function applyDocumentTableFormat(style: DocumentTableStyle | undefined, previous: DocumentTableStyle): DocumentTableStyle {
  const next = { ...style }
  for (const key of documentTableRevisionStyleFields) delete next[key]
  return { ...next, ...documentTableFormatSnapshot(previous) }
}

export function reconcileTrackedDocumentTableFormats(before: DocumentModel, after: DocumentModel,
  pending: readonly DocumentTableFormatRevision[], tableIds: readonly string[], tracking: boolean, actor: DocumentRevisionActor, date: string): DocumentTableFormatRevision[] {
  const revisions = new Map(pending.map(change => [change.tableId, change]))
  for (const tableId of new Set([...revisions.keys(), ...tableIds])) {
    const prior = documentTableFormatRevisionOwner(before, tableId), current = documentTableFormatRevisionOwner(after, tableId)
    const existing = revisions.get(tableId)
    if (existing && (!prior || !current || !sameDocumentBlockHost(prior.host, current.host))) throw new RangeError('待定表格属性修订的宿主已失效。')
    if (!tracking || !prior || !current || current.host && current.host.kind !== 'story'
      || !sameDocumentBlockHost(prior.host, current.host)) continue
    const oldStyle = format(prior.table.style), newStyle = format(current.table.style)
    if (equivalentModelData(oldStyle, newStyle)) continue
    if (existing) {
      if (equivalentModelData(existing.before, newStyle)) revisions.delete(tableId)
    } else revisions.set(tableId, { id: documentId('table-format'), kind: 'formatting', tableId,
      author: actor.author || actor.userId, authorId: actor.userId, date, before: cloneModel(oldStyle) })
  }
  return [...revisions.values()]
}
