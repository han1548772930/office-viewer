/** Office font sizes use points; Canvas font declarations use CSS pixels (96 dpi). */
export function canvasFontMatches(font, pointSize, family) {
  const pixels = Number(font.match(/(\d+(?:\.\d+)?)px/u)?.[1])
  return Number.isFinite(pixels) && Math.abs(pixels - pointSize * 96 / 72) < .001 && font.includes(family)
}

/** Draft browser observation: capture actual Canvas2D frames without a production debug API. */
export async function installSheetCanvasFrameClock(page) {
  await page.clock.install({ time: new Date('2030-01-01T00:00:00Z') })
  await page.addInitScript(() => {
    const fillRect = CanvasRenderingContext2D.prototype.fillRect, drawImage = CanvasRenderingContext2D.prototype.drawImage
    const visible = context => context.canvas instanceof HTMLCanvasElement && context.canvas.closest('.canvas-surface')
    CanvasRenderingContext2D.prototype.fillRect = function (x, y, width, height) {
      if (visible(this)) {
        if (x === 0 && y === 0 && width > 100 && height > 100) this.canvas.sheetInteractionRects = []
        ;(this.canvas.sheetInteractionRects ??= []).push({ x, y, width, height, color: this.fillStyle })
      }
      return fillRect.call(this, x, y, width, height)
    }
    CanvasRenderingContext2D.prototype.drawImage = function (...args) {
      if (visible(this) && args[1] === 0 && args[2] === 0 && args[3] === this.canvas.width && args[4] === this.canvas.height) this.canvas.sheetInteractionRects = []
      return drawImage.apply(this, args)
    }
    window.sheetCanvasFrameLog = []
    document.addEventListener('office-canvas-rendered', event => {
      const canvas = event.target.querySelector('.canvas-surface canvas')
      if (!canvas) return
      window.sheetCanvasFrameLog.push({ time: performance.now(), rects: (canvas.sheetInteractionRects ?? []).slice() })
      if (window.sheetCanvasFrameLog.length > 256) window.sheetCanvasFrameLog.shift()
    })
  })
  await page.reload()
  await page.getByRole('grid', { name: '工作表画布', exact: true }).waitFor({ state: 'visible' })
  await page.evaluate(() => document.fonts.ready.then(() => undefined))
  await page.clock.pauseAt(new Date('2030-01-02T00:00:00Z'))
  await page.clock.runFor(64)
}
export function sheetCanvasFrames(page) { return page.evaluate(() => window.sheetCanvasFrameLog ?? []) }
