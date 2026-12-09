// Keep two module builds active. After a failure, drain the running builds
// before returning so callers cannot start Vite with incomplete WASM output.
export async function runWasmBuildQueue(scripts, build) {
  let next = 0
  let failure = 0
  let failureError

  async function worker() {
    while (failure === 0 && next < scripts.length) {
      const script = scripts[next++]
      try {
        const code = await build(script)
        if (code !== 0) failure ||= code
      } catch (error) {
        failure ||= 1
        failureError ??= error
      }
    }
  }

  await Promise.all([worker(), worker()])
  if (failureError) throw failureError
  return failure
}
