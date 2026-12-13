import { expect, test } from '@playwright/test'
import { fileURLToPath } from 'node:url'

const renderer = '/@fs/' + fileURLToPath(new URL('../../packages/office-studio/src/rendering/', import.meta.url)).replace(/\\/gu, '/')

test('retained and direct passes composite translucent images identically on WebGPU and Canvas2D', async ({ page }) => {
  await page.goto('/')
  const available = await page.evaluate(async () => {
    const gpu = (navigator as Navigator & { gpu?: { requestAdapter(): Promise<unknown> } }).gpu
    return !!await gpu?.requestAdapter()
  })
  test.skip(!available, 'A real WebGPU adapter is required for this comparison')
  const comparisons = await page.evaluate(async base => {
    const { createCanvas2DDriver } = await import(base + 'canvas2d.ts') as typeof import('../../packages/office-studio/src/rendering/canvas2d')
    const { createWebGPUDriver } = await import(base + 'webgpu.ts') as typeof import('../../packages/office-studio/src/rendering/webgpu')
    const cpu = document.createElement('canvas'), gpu = document.createElement('canvas')
    const errors: string[] = []
    const accelerated = await createWebGPUDriver(gpu, message => errors.push(message))
    const reference = createCanvas2DDriver(cpu)
    const read = (canvas: HTMLCanvasElement) => {
      const output = document.createElement('canvas')
      output.width = canvas.width
      output.height = canvas.height
      const paint = output.getContext('2d')!
      paint.drawImage(canvas, 0, 0)
      return paint.getImageData(0, 0, canvas.width, canvas.height).data
    }
    const source = document.createElement('canvas')
    source.width = source.height = 8
    const paint = source.getContext('2d')!
    paint.fillStyle = 'rgba(32,192,96,0.5)'
    paint.fillRect(0, 0, 8, 8)
    const commands = [{ kind: 'rect', x: 0, y: 0, width: 12, height: 8, fill: 'rgba(255,0,0,0.5)' }] as const
    const retainedBackground = { commands }
    const differences: number[] = []
    try {
      for (const ratio of [1, 2]) {
        for (const driver of [reference, accelerated]) driver.resize(16, 8, ratio)
        for (const x of [0, 4, 8]) {
          const scene = { width: 16, height: 8, background: '#ffffff', retainedBackground: x ? retainedBackground : undefined,
            commands: [...commands, { kind: 'image', source, sourceVersion: 1, opacity: .5, x, y: 0, width: 8, height: 8 }] } as const
          reference.render(scene)
          accelerated.render(scene)
          const expected = read(cpu), actual = read(gpu)
          let max = 0
          for (let i = 0; i < expected.length; i++) max = Math.max(max, Math.abs(expected[i]! - actual[i]!))
          differences.push(max)
        }
      }
      return { differences, errors }
    } finally { accelerated.dispose(); reference.dispose() }
  }, renderer)
  expect(comparisons.errors).toEqual([])
  expect(comparisons.differences).toHaveLength(6)
  expect(Math.max(...comparisons.differences)).toBeLessThanOrEqual(2)
})
