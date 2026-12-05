/** Shared physical layout budget. Successful discovery may continue beyond a
 * short retry window, but no source replay may grow without a finite bound. */
export const DOCUMENT_PHYSICAL_FRAME_LIMIT = 40_000

/** One retry must learn a new destination or a changed retained geometry.
 * This counter owns no layouts and cannot be replenished by rolling back. */
export class DocumentFrameReplayBudget {
  private passes = 0
  private previous: number | undefined

  observe(version: number): boolean {
    if (!Number.isSafeInteger(version) || version < 0 || this.previous !== undefined && version < this.previous) {
      throw new RangeError('目的帧回放版本必须单调且为非负安全整数。')
    }
    if (version === this.previous) return false
    this.previous = version
    return ++this.passes < DOCUMENT_PHYSICAL_FRAME_LIMIT
  }
}
