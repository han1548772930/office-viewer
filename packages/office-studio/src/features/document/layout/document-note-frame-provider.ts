import type { LayoutPage } from './document-layout-types'
import type { DocumentFlowPageFrame, DocumentSectionFlow } from './document-section-flow'

interface PreparedNoteFrame { physical: LayoutPage; frame: DocumentFlowPageFrame }

/** A note stream owns committed local-to-physical indices. Preview uses the
 * same geometry builder but never appends body pages or records ownership. */
export class DocumentNoteFrameProvider<Prepared extends PreparedNoteFrame> {
  readonly frames = new Map<number, Prepared>()
  private readonly indices = new Map<number, number>()

  private readonly body: DocumentSectionFlow
  private readonly firstPhysicalPage: number
  private readonly prepare: (page: LayoutPage, local: number) => Prepared
  constructor(body: DocumentSectionFlow, firstPhysicalPage: number,
    prepare: (page: LayoutPage, local: number) => Prepared) {
    this.body = body
    this.firstPhysicalPage = firstPhysicalPage
    this.prepare = prepare

    if (!Number.isSafeInteger(firstPhysicalPage) || firstPhysicalPage < 0 || firstPhysicalPage >= 40_000) {
      throw new RangeError('注释起始页索引超出物理页预算。')
    }
  }

  read(local: number): DocumentFlowPageFrame {
    const prepared = this.resolve(local, true)
    if (!prepared) throw new RangeError('注释物理页提供器无法提交目的帧。')
    this.indices.set(local, prepared.physical.index)
    this.frames.set(prepared.physical.index, prepared)
    return prepared.frame
  }

  preview(local: number): DocumentFlowPageFrame | undefined {
    return this.previewPrepared(local)?.frame
  }

  /** Inspect derived host mode as well as geometry, without committing either. */
  previewPrepared(local: number): Prepared | undefined { return this.resolve(local, false) }

  /** Virtual predecessor indices belong only to this speculative sequence. */
  previewSequence(): (local: number) => Prepared | undefined {
    const indices = new Map(this.indices), frames = new Map(this.frames), physical = this.body.physicalPagePreviewSequence()
    return local => {
      const prepared = this.resolve(local, false, indices, frames, physical)
      if (prepared) { indices.set(local, prepared.physical.index); frames.set(prepared.physical.index, prepared) }
      return prepared
    }
  }

  private resolve(local: number, commit: boolean, indices = this.indices, frames = this.frames,
    physical?: (index: number) => LayoutPage | undefined): Prepared | undefined {
    if (!Number.isSafeInteger(local) || local < 0 || local >= 40_000) throw new RangeError('注释局部页索引超出预算。')
    const committed = indices.get(local)
    if (committed !== undefined) return frames.get(committed)
    const previous = indices.get(local - 1)
    if (local > 0 && previous === undefined) {
      if (commit) throw new RangeError('注释页面提交必须沿已知前驱顺序推进。')
      return undefined
    }
    let index = local === 0 ? this.firstPhysicalPage : previous! + 1
    while (index < 40_000) {
      let page: LayoutPage | undefined
      if (commit) {
        while (this.body.pages.length <= index) this.body.appendAuxiliaryPage()
        page = this.body.pages[index]
      } else page = physical ? physical(index) : this.body.previewPhysicalPage(index)
      if (!page) return undefined
      if (!page.isParityBlank) return this.prepare(page, local)
      index++
    }
    throw new RangeError('注释页面查找超过物理页预算。')
  }
}
