import type { Page } from '@playwright/test'

type WorkbenchRuntime = typeof import('../../../examples/workbench/src/runtime')

/** Retain the imported module across CDP calls; release it even if an assertion fails.
 * Importing and synchronously mutating inside one async evaluation intermittently
 * loses its Promise in Edge after the mutation has already run. Never retry edits.
 */
export async function evaluateWorkbench<Result, Arg = undefined>(page: Page,
  run: (runtime: WorkbenchRuntime, arg: Arg) => Result | Promise<Result>, arg?: Arg): Promise<Result> {
  const runtime = await page.evaluateHandle(async () => {
    const resource = performance.getEntriesByType('resource').find(entry => /\/src\/runtime\.ts(?:\?|$)/.test(entry.name))
    if (!resource) throw new Error('Workbench runtime has not loaded')
    return await import(resource.name) as WorkbenchRuntime
  })
  try { return await runtime.evaluate<Result, Arg>(run as Parameters<typeof runtime.evaluate<Result, Arg, WorkbenchRuntime>>[0], arg as Arg) }
  finally { await runtime.dispose() }
}
