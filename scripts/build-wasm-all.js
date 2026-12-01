import { spawn } from 'node:child_process'
import { dirname } from 'node:path'
import { fileURLToPath } from 'node:url'

const workspace = dirname(fileURLToPath(new URL('../package.json', import.meta.url)))
const pnpm = process.env.npm_execpath
if (!pnpm) throw new Error('请通过 pnpm run build:wasm:all 启动 WASM 并行构建。')

// pnpm may be a native executable or a Node.js CLI, depending on its installation.
// Execute its real entry directly so Windows does not reinterpret script names.
const nodeCLI = /\.[cm]?js$/i.test(pnpm)
const command = nodeCLI ? process.execPath : pnpm
const prefix = nodeCLI ? [pnpm] : []
const scripts = ['build:wasm', 'build:compute', 'build:writer', 'build:bridge']

const results = await Promise.all(scripts.map(script => new Promise(resolve => {
  console.log(`[wasm] ${script}`)
  const child = spawn(command, [...prefix, 'run', script], { cwd: workspace, stdio: 'inherit' })
  child.once('error', error => {
    console.error(`[wasm] ${script}: ${error.message}`)
    resolve({ script, code: 1 })
  })
  child.once('close', (code, signal) => {
    if (code !== 0) console.error(`[wasm] ${script} 构建失败（${signal ?? code ?? 'unknown'}）。`)
    resolve({ script, code: code ?? 1 })
  })
})))

const failures = results.filter(result => result.code !== 0)
if (failures.length) {
  console.error(`[wasm] 构建失败：${failures.map(result => result.script).join(', ')}`)
  process.exitCode = 1
}
