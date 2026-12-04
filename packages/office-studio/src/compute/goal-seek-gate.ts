import type { GoalSeekAction, GoalSeekState } from './goal-seek-protocol.ts'

/** Controls only the current request. Waiters are woken by control/cancel;
 * no busy polling, external mutations or timers run while paused. */
export class GoalSeekGate {
  private mode: 'running' | 'paused' | 'stopped' = 'running'
  private stepUntil = 0
  private iteration = 0
  private wake?: () => void
  onChange?: () => void
  get paused(): boolean { return this.mode === 'paused' && this.iteration >= this.stepUntil }
  get stopped(): boolean { return this.mode === 'stopped' }
  update(state: Pick<GoalSeekState, 'iteration'>): void { this.iteration = state.iteration }
  control(action: GoalSeekAction): void {
    if (this.stopped) return
    if (action === 'stop') this.mode = 'stopped'
    else if (action === 'resume') this.mode = 'running'
    else { this.mode = 'paused'; this.stepUntil = this.iteration + Number(action === 'step') }
    this.wake?.(); this.onChange?.()
  }
  async checkpoint(state: Pick<GoalSeekState, 'iteration'>, check: () => void): Promise<void> {
    this.iteration = state.iteration
    while (this.paused) {
      check(); this.onChange?.()
      if (!this.paused) break
      await new Promise<void>(resolve => { this.wake = resolve })
      this.wake = undefined; check()
    }
    check()
  }
  dispose(): void { this.mode = 'stopped'; this.wake?.(); this.wake = undefined; this.onChange = undefined }
}
