import { spawn } from 'node:child_process'
import { dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { runWasmBuildQueue } from './wasm-build-queue.js'

const workspace = dirname(fileURLToPath(new URL('../package.json', import.meta.url)))
const pnpm = process.env.npm_execpath
if (!pnpm) throw new Error('请通过 pnpm run build:wasm:all 启动 WASM 构建。')

// pnpm may be a native executable or a Node.js CLI, depending on its installation.
// Execute its real entry directly so Windows does not reinterpret script names.
const nodeCLI = /\.[cm]?js$/i.test(pnpm)
const command = nodeCLI ? process.execPath : pnpm
const prefix = nodeCLI ? [pnpm] : []
const scripts = ['build:wasm', 'build:compute', 'build:writer', 'build:bridge', 'build:pdf']
const env = { ...process.env, CARGO_BUILD_JOBS: process.env.CARGO_BUILD_JOBS ?? '2' }

process.exitCode = await runWasmBuildQueue(scripts, async script => {
  console.log(`[wasm] ${script}`)
  const code = await new Promise(resolve => {
    const child = spawn(command, [...prefix, 'run', script], { cwd: workspace, env, stdio: 'inherit' })
    child.once('error', error => {
      console.error(`[wasm] ${script}: ${error.message}`)
      resolve(1)
    })
    child.once('close', (exitCode, signal) => {
      if (exitCode !== 0) console.error(`[wasm] ${script} 构建失败（${signal ?? exitCode ?? 'unknown'}）。`)
      resolve(exitCode ?? 1)
    })
  })
  return code
}, { serial: env.CARGO_BUILD_JOBS === '1' })
