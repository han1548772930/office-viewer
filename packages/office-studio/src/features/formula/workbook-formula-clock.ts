/** The volatile inputs used by all formula reads of one workbook calculation. */
export interface WorkbookFormulaClock {
  readonly nowMs: number
  readonly randomSeed: number
}

const clocks = new WeakMap<object, WorkbookFormulaClock>()

export function createWorkbookFormulaClock(nowMs = Date.now(),
  randomSeed = (nowMs ^ Math.floor(Math.random() * 0x1_0000_0000)) >>> 0): WorkbookFormulaClock {
  return Object.freeze({ nowMs, randomSeed })
}

export function workbookFormulaClock(owner: object): WorkbookFormulaClock {
  const current = clocks.get(owner)
  if (current) return current
  const clock = createWorkbookFormulaClock()
  clocks.set(owner, clock)
  return clock
}

export function copyWorkbookFormulaClock<Snapshot extends object>(source: object, target: Snapshot): Snapshot {
  clocks.set(target, workbookFormulaClock(source))
  return target
}

export function setWorkbookFormulaClock(owner: object, clock: WorkbookFormulaClock): void {
  clocks.set(owner, clock)
}

export function workbookFormulaClockOptions(owner: object): { now: Date; randomSeed: number } {
  const clock = workbookFormulaClock(owner)
  return { now: new Date(clock.nowMs), randomSeed: clock.randomSeed }
}

export function preserveWorkbookFormulaClock(source: object, target: object): void {
  if (!clocks.has(target)) copyWorkbookFormulaClock(source, target)
}
