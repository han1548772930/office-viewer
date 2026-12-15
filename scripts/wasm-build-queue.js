// Respect a single-job build across modules. After a failure, drain running builds
// before returning so callers cannot start Vite with incomplete WASM output.
export async function runWasmBuildQueue(scripts, build, { serial = false } = {}) {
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

  if (serial) await worker()
  else await Promise.all([worker(), worker()])
  if (failureError) throw failureError
  return failure
}
