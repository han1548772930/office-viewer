import type { DocumentLayout } from './document-layout-types'
import type { DocumentFlowCheckpoint, DocumentSectionFlow } from './document-section-flow'
import { documentLayoutAppendCheckpoint } from './document-layout-checkpoint'
import { DocumentFrameReplayBudget } from './document-frame-replay'

/** One owned story can be appended through multiple independent note models.
 * Keep their source jobs until publication so a late physical frame discovery
 * can reconsider every earlier append with the same retained allocations. */
export class DocumentLayoutReplayJournal {
  private readonly jobs: Array<() => void> = []
  private failed = false
  private readonly flowCheckpoint: DocumentFlowCheckpoint | undefined
  private readonly restoreLayouts: Array<() => void>
  private readonly restoreState: () => void

  constructor(flow: DocumentSectionFlow, layouts: readonly DocumentLayout[], checkpointState: () => (() => void)) {
    const checkpoint = flow.checkpoint({ allPages: true })
    this.flowCheckpoint = checkpoint
    this.restoreLayouts = checkpoint ? layouts.map(documentLayoutAppendCheckpoint) : []
    this.restoreState = checkpoint ? checkpointState() : () => {}
  }

  append(source: () => void): void {
    if (this.failed) throw new RangeError('已失败的故事事务不能继续追加来源。')
    // Unmanaged external effects retain the ordinary append path; a journal
    // never silently replays callbacks that did not provide a checkpoint.
    if (!this.flowCheckpoint) { source(); return }
    this.jobs.push(source)
    let version = this.flowCheckpoint.frameVersion()
    try {
      source()
      const budget = new DocumentFrameReplayBudget()
      while (this.flowCheckpoint.frameVersion() !== version) {
        if (!budget.observe(this.flowCheckpoint.frameVersion())) throw new RangeError('跨来源注释故事的实际目的帧回放没有进展或超过物理帧预算。')
        this.restore()
        version = this.flowCheckpoint.frameVersion()
        for (const replay of this.jobs) replay()
      }
    } catch (error) {
      this.restore(); this.failed = true
      throw error
    }
  }

  private restore(): void {
    for (const restore of this.restoreLayouts) restore()
    this.flowCheckpoint?.restore()
    this.restoreState()
  }
}
