import type { Locator } from '@playwright/test'

declare global {
  interface HTMLCanvasElement {
    __officeFrameProbe?: HTMLCanvasElement
  }
}

/** Install in the page before the action under test. WebGPU needs synchronous
 * readback at submit time, before presentation discards the current texture. */
export function installCanvasFrameProbe(selector: string) {
  document.addEventListener('office-canvas-rendered', event => {
    if (!(event.target instanceof Element)) return
    const canvas = event.target.querySelector(selector)
    if (!(canvas instanceof HTMLCanvasElement) || !canvas.width || !canvas.height) return
    if (canvas.dataset.renderBackend === 'canvas2d') {
      canvas.__officeFrameProbe = canvas
      return
    }
    const frame = canvas.__officeFrameProbe ??= document.createElement('canvas')
    if (frame.width !== canvas.width) frame.width = canvas.width
    if (frame.height !== canvas.height) frame.height = canvas.height
    const context = frame.getContext('2d')
    if (!context) throw new Error('Canvas2D readback unavailable')
    context.globalCompositeOperation = 'copy'
    context.drawImage(canvas, 0, 0)
  })
}

/** Return numeric evidence only. Keep the full pixel buffer in the page. */
export async function readCanvasFrame(locator: Locator) {
  return locator.evaluate(async element => {
    await new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve())))
    if (!(element instanceof HTMLCanvasElement)) throw new Error('Expected a canvas')
    const frame = element.__officeFrameProbe
    if (!frame || frame.width !== element.width || frame.height !== element.height) throw new Error('Missing current canvas frame')
    const context = frame.getContext('2d')
    if (!context) throw new Error('Canvas2D readback unavailable')
    const { width, height } = frame
    const { data } = context.getImageData(0, 0, width, height)
    let nonWhitePixels = 0
    const colors = new Set<number>()
    for (let index = 0; index < data.length; index += 4) {
      if (!data[index + 3]) continue
      const color = data[index]! << 16 | data[index + 1]! << 8 | data[index + 2]!
      if (color !== 0xffffff) nonWhitePixels++
      if (colors.size < 512) colors.add(color)
    }
    const bytes = new Uint8Array(await crypto.subtle.digest('SHA-256', data))
    const digest = Array.from(bytes, byte => byte.toString(16).padStart(2, '0')).join('')
    return { width, height, nonWhitePixels, distinctColors: colors.size, digest }
  })
}
