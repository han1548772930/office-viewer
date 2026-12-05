export interface DocumentCaretClock {
  setInterval(callback: () => void, delay: number): ReturnType<typeof setInterval>
  clearInterval(handle: ReturnType<typeof setInterval>): void
}

/** Own the caret timer only while the current editor can draw a blinking caret.
 * ONLYOFFICE word/sdk-all.js fH/ks (99dbe255893b) similarly starts/stops its caret
 * timer independently of document content drawing. Keep this editor's cadence.
 */
export function createDocumentCaretBlink(blink: () => void, clock: DocumentCaretClock = globalThis) {
  let timer: ReturnType<typeof setInterval> | undefined
  let generation = 0
  let disposed = false
  const stop = () => {
    generation++
    if (timer !== undefined) clock.clearInterval(timer)
    timer = undefined
  }
  return {
    setEnabled(enabled: boolean) {
      if (disposed) return
      if (!enabled) { stop(); return }
      if (timer !== undefined) return
      const current = ++generation
      timer = clock.setInterval(() => {
        if (!disposed && current === generation) blink()
      }, 530)
    },
    dispose() { disposed = true; stop() },
  }
}
