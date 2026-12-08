import { chromium } from '@playwright/test'
import { build, preview } from 'vite'
import { cp, mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises'
import { isAbsolute, relative, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const workspaceRoot = fileURLToPath(new URL('../..', import.meta.url))
const configFile = resolve(workspaceRoot, 'tests/benchmarks/vite.config.ts')
const outputDirectory = resolve(workspaceRoot, 'docs/feature-evidence/benchmarks')
const args = parseArgs(process.argv.slice(2))

const temporaryRoot = resolve(workspaceRoot, '.codex-artifacts/tmp')
await mkdir(temporaryRoot, { recursive: true })
const buildDirectory = await mkdtemp(resolve(temporaryRoot, 'compute-benchmark-build-'))
let server, browser
try {
  // Resolve the module graph before opening the browser. Dev-server transforms
  // and dependency scanning must not consume the navigation or task budgets.
  await build({ configFile, publicDir: false, build: { outDir: buildDirectory, emptyOutDir: false,
    rolldownOptions: { input: resolve(workspaceRoot, 'tests/benchmarks/compute-benchmark.html') } } })
  await cp(resolve(workspaceRoot, 'public/compute'), resolve(buildDirectory, 'compute'), { recursive: true })
  server = await preview({ configFile, publicDir: false, build: { outDir: buildDirectory },
    preview: { host: '127.0.0.1', port: args.port, strictPort: true } })
  const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Vite preview did not bind an IPv4/IPv6 TCP port')
  const baseUrl = `http://127.0.0.1:${address.port}`
  browser = await chromium.launch({ channel: args.channel, headless: true })
  const page = await browser.newPage({ viewport: { width: args.width, height: args.height }, deviceScaleFactor: args.dpr })
  await page.goto(`${baseUrl}/tests/benchmarks/compute-benchmark.html`, { waitUntil: 'domcontentloaded' })
  await page.waitForFunction(() => document.querySelector('#status')?.textContent === 'ready')
  const result = await page.evaluate(({ sizes, iterations }) => window.computeBenchmark.run({ sizes, iterations }), {
    sizes: args.sizes,
    iterations: args.iterations,
  })
  result.methodology.serving = 'Production bundle served by Vite preview; build and asset copying finish before browser navigation and are excluded from task samples.'
  const stamp = result.generatedAt.replaceAll(/[:.]/g, '-')
  const jsonPath = resolve(args.output ?? outputDirectory, `compute-${stamp}.json`)
  await mkdir(args.output ?? outputDirectory, { recursive: true })
  await writeFile(jsonPath, `${JSON.stringify(result, null, 2)}\n`, 'utf8')
  process.stdout.write(`${JSON.stringify({ jsonPath, result }, null, 2)}\n`)
} finally {
  try { await browser?.close() }
  finally {
    try { await server?.close() }
    finally {
      const ownedPath = relative(temporaryRoot, buildDirectory)
      if (!ownedPath || ownedPath.startsWith('..') || isAbsolute(ownedPath)) throw new Error('Benchmark build cleanup escaped its temporary root')
      await rm(buildDirectory, { recursive: true, force: true })
    }
  }
}

function parseArgs(values) {
  const options = { sizes: [4096, 16384], iterations: 3, port: 0, channel: 'chrome', width: 1440, height: 900, dpr: 1, output: undefined }
  for (let index = 0; index < values.length; index += 1) {
    const value = values[index]
    if (value === '--sizes') options.sizes = String(values[++index] ?? '').split(',').map((entry) => Number(entry)).filter((entry) => Number.isSafeInteger(entry) && entry > 0)
    else if (value === '--iterations') options.iterations = Number(values[++index])
    else if (value === '--port') options.port = Number(values[++index])
    else if (value === '--channel') options.channel = String(values[++index])
    else if (value === '--width') options.width = Number(values[++index])
    else if (value === '--height') options.height = Number(values[++index])
    else if (value === '--dpr') options.dpr = Number(values[++index])
    else if (value === '--output') options.output = resolve(workspaceRoot, String(values[++index]))
    else throw new Error(`Unknown argument: ${value}`)
  }
  if (!options.sizes.length || !Number.isSafeInteger(options.iterations) || options.iterations < 1) throw new Error('Use positive --sizes and --iterations values')
  if (!Number.isSafeInteger(options.port) || options.port < 0 || options.port > 65535) throw new Error('Invalid --port')
  if (!Number.isFinite(options.dpr) || options.dpr <= 0) throw new Error('Invalid --dpr')
  return options
}
