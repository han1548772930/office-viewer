/** One report planner can be consumed synchronously or cooperatively in a Worker. */
export type PivotCalculationSteps<T> = Generator<void, T, void>
export interface PivotCalculationScheduler { check(): void; yieldWork(): Promise<void> }
export const PIVOT_PLAN_CHUNK = 1024

export function consumePivotCalculation<T>(steps: PivotCalculationSteps<T>): T {
  let next = steps.next()
  while (!next.done) next = steps.next()
  return next.value
}

export async function consumePivotCalculationAsync<T>(steps: PivotCalculationSteps<T>, scheduler: PivotCalculationScheduler): Promise<T> {
  try {
    scheduler.check()
    let next = steps.next()
    while (!next.done) {
      await scheduler.yieldWork()
      scheduler.check()
      next = steps.next()
    }
    scheduler.check()
    return next.value
  } finally { steps.return(undefined as never) }
}

/** Stable merge order matches Array.sort, with checkpoints between comparison batches. */
export function* sortPivotCalculationItems<T>(items: readonly T[], compare: (left: T, right: T) => number): PivotCalculationSteps<T[]> {
  let source: T[] = [], target = new Array<T>(items.length), work = 0
  for (const item of items) { source.push(item); if (++work % PIVOT_PLAN_CHUNK === 0) yield }
  for (let width = 1; width < source.length; width *= 2) {
    for (let start = 0; start < source.length; start += width * 2) {
      const middle = Math.min(start + width, source.length), end = Math.min(start + width * 2, source.length)
      let left = start, right = middle
      for (let position = start; position < end; position++) {
        target[position] = right >= end || left < middle && !(compare(source[left]!, source[right]!) > 0)
          ? source[left++]! : source[right++]!
        if (++work % PIVOT_PLAN_CHUNK === 0) yield
      }
    }
    const previous = source; source = target; target = previous
  }
  return source
}
