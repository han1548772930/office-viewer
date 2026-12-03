import { yieldHostTask } from '../platform/host-task-yield'

export interface WorkbookPreparationSliceOptions {
  check?: () => void
  yieldHost?: () => Promise<void>
}

/** Bound host work while keeping one cancellation/deadline owner across stages. */
export function workbookPreparationSlice(options: WorkbookPreparationSliceOptions = {}) {
  const check = options.check ?? (() => {})
  const yieldHost = options.yieldHost ?? yieldHostTask
  let count = 0, started = performance.now()
  check()
  return {
    check,
    shouldYield(): boolean { return ++count >= 512 || count % 32 === 0 && performance.now() - started >= 8 },
    async yield(): Promise<void> { check(); await yieldHost(); check(); count = 0; started = performance.now() },
  }
}
