import { DocHostKind, DocNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentLayout } from '../layout/document-layout-types'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentModelForBlockHost } from '../services/document-block-host'
import type { DocumentWatermarkPageAnchor } from './document-watermark-page-anchors'
import { documentWatermarkTablePageContinuations, type DocumentWatermarkTableContinuation } from './document-watermark-table-flow'
import { documentWatermarkStructurePageSource, type DocumentWatermarkStructureSource } from './document-watermark-structural-flow'

type NoteHost = Extract<DocumentAuxiliaryBlockHost, { kind: 'note' }>
type FlowCutPosition = { blockId: string; pageIndex: number; owner: DocumentWatermarkPageAnchor['owner']; lineTop: number }
export type DocumentWatermarkPageFlowCut = FlowCutPosition & (
  { blockKind: 'table'; tableContinuation: DocumentWatermarkTableContinuation }
  | { blockKind: 'structure'; structureSource: DocumentWatermarkStructureSource }
)

/** Splitting a native row must include its complete physical tail. These
 * additional cuts carry no drawing or rule and do not extend watermark scope. */
export function documentWatermarkPageFlowCuts(model: DocumentModel, layout: DocumentLayout,
  anchors: readonly DocumentWatermarkPageAnchor[]): DocumentWatermarkPageFlowCut[] {
  const projected = anchors.filter(anchor => anchor.blockKind === 'table' || anchor.blockKind === 'structure')
  if (!projected.length) return []
  const sources = new Set(projected.map(anchor => `${anchor.owner}/${anchor.blockId}/${anchor.blockKind}`))
  const seen = new Set(projected.map(anchor => `${anchor.owner}/${anchor.blockId}/${anchor.noteDecorationSource?.sourcePageIndex ?? anchor.pageIndex}`))
  const hosts = new Map<string, NoteHost | undefined>([['document', undefined]])
  for (const content of layout.auxiliaryContent ?? []) if (content.host.kind === DocHostKind.Note) {
    hosts.set(`${content.host.noteKind}/${content.host.noteId}`, content.host)
  }
  const cuts: DocumentWatermarkPageFlowCut[] = []
  const append = (cut: DocumentWatermarkPageFlowCut) => {
    const key = `${cut.owner}/${cut.blockId}/${cut.pageIndex}`
    if (seen.has(key)) return
    if (cuts.length >= 4096) throw new RangeError('完整物理表格页流超过4096个切点预算。')
    seen.add(key); cuts.push(cut)
  }
  for (const host of hosts.values()) {
    const scoped = host ? documentModelForBlockHost(model, host) : model
    const owner = host ? host.noteKind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes' : 'document'
    const structures = [...new Set(projected.filter(anchor => anchor.owner === owner && anchor.blockKind === 'structure').map(anchor => anchor.blockId))]
    for (const page of layout.pages) {
      if (page.isParityBlank) continue
      for (const source of documentWatermarkTablePageContinuations(scoped, layout, page.index, host)) {
        const blockId = source.tableContinuation.tableId
        if (sources.has(`${owner}/${blockId}/table`)) append({ ...source, blockId, pageIndex: page.index, owner, blockKind: 'table' })
      }
      for (const blockId of structures) {
        const source = documentWatermarkStructurePageSource(model, layout, page.index, host, blockId)
        if (source && (source.structureSource.row > 0 || source.structureSource.consumedHeight > 0)) {
          append({ blockId, pageIndex: page.index, owner, blockKind: 'structure', lineTop: source.lineTop, structureSource: source.structureSource })
        }
      }
    }
  }
  return cuts.sort((left, right) => left.pageIndex - right.pageIndex || left.lineTop - right.lineTop)
}
