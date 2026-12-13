import { createRenderSurface } from '../../rendering/createRenderSurface.ts'
import type { RenderSurface } from '../../rendering/contracts.ts'
import { createSheetPrintPageScene } from './sheet-print-scene.ts'
import type { PreparedSheetPrint } from './sheet-print-preparation.ts'
import { assertSheetPrintTask, yieldSheetPrint, waitSheetPrint, type SheetPrintTaskOptions } from './sheet-print-layout.ts'
import { SheetPrintError } from './sheet-print-model.ts'

export interface SheetPrintOutputOptions extends SheetPrintTaskOptions { dpr?: number; beforePrint?(): void; onPrintClosed?(): void }
function canvasBlob(canvas: HTMLCanvasElement, options: SheetPrintTaskOptions): Promise<Blob> {
  return new Promise((resolve, reject) => canvas.toBlob(blob => {
    try { assertSheetPrintTask(options); if (!blob) throw new SheetPrintError('SHEET_PRINT_ENCODING', '无法编码打印页面。'); resolve(blob) } catch (error) { reject(error) }
  }, 'image/png'))
}
/** The frame owns only rasterized pages. Printing never exposes the app shell,
 * protected off-page content, controls or selection overlays to the browser. */
export async function outputSheetPrint(prepared: PreparedSheetPrint, options: SheetPrintOutputOptions = {}): Promise<boolean> {
  assertSheetPrintTask(options)
  const frame = document.createElement('iframe'), urls: string[] = [], surfaceHost = document.createElement('div'), watermarkCanvas = document.createElement('canvas')
  frame.title = `${prepared.workbook.name} — 打印`; frame.setAttribute('aria-hidden', 'true')
  Object.assign(frame.style, { position: 'fixed', width: '1px', height: '1px', right: '0', bottom: '0', border: '0', opacity: '0', pointerEvents: 'none' })
  Object.assign(surfaceHost.style, { position: 'fixed', left: '-100000px', top: '0', width: '1px', height: '1px', pointerEvents: 'none' })
  let released = false, printing = false, closeTimer: ReturnType<typeof setTimeout> | undefined, surface: RenderSurface | undefined
  const totalMaximum = options.maxWorkingBytes ?? 256 * 1024 * 1024
  const dispose = () => {
    if (released) return
    released = true; if (closeTimer) clearTimeout(closeTimer)
    options.signal?.removeEventListener('abort', dispose); frame.contentWindow?.removeEventListener('afterprint', dispose)
    for (const url of urls) URL.revokeObjectURL(url)
    surface?.dispose(); surface = undefined; surfaceHost.remove(); watermarkCanvas.width = watermarkCanvas.height = 1; frame.remove()
    if (printing) options.onPrintClosed?.()
  }
  options.signal?.addEventListener('abort', dispose, { once: true })
  try {
    document.body.appendChild(surfaceHost); document.body.appendChild(frame)
    const target = frame.contentDocument, output = frame.contentWindow
    if (!target || !output) throw new SheetPrintError('SHEET_PRINT_FRAME', '无法创建独立打印页面。')
    target.open(); target.write('<!doctype html><html><head><meta charset="utf-8"></head><body></body></html>'); target.close()
    target.title = prepared.workbook.name
    const style = target.createElement('style')
    const rules = ['html,body{margin:0;padding:0;background:#fff}*{box-sizing:border-box}.office-print-page{display:block;overflow:hidden;break-after:page;page-break-after:always}.office-print-page:last-child{break-after:auto;page-break-after:auto}.office-print-page img{display:block;width:100%;height:100%}@media print{html,body{-webkit-print-color-adjust:exact;print-color-adjust:exact}}']
    const sizes = new Map<string, string>()
    for (const page of prepared.plan.pages) {
      const key = `${page.size.w}:${page.size.h}`
      if (!sizes.has(key)) { const name = `office_paper_${sizes.size}`; sizes.set(key, name); rules.push(`@page ${name}{size:${page.size.w}px ${page.size.h}px;margin:0}`) }
    }
    const first = prepared.plan.pages[0]!
    rules.push(`@page{size:${first.size.w}px ${first.size.h}px;margin:0}`)
    style.textContent = rules.join('\n'); target.head.appendChild(style)
    const initializing = createRenderSurface(surfaceHost, { preferredBackend: 'webgpu' }).then(value => {
      try { if (released) throw new DOMException('打印画布已取消。', 'AbortError'); assertSheetPrintTask(options); return value }
      catch (error) { value.dispose(); throw error }
    })
    surface = await waitSheetPrint(initializing, options)
    let encodedBytes = 0, decodedBytes = 0
    for (const [index, page] of prepared.plan.pages.entries()) {
      assertSheetPrintTask(options)
      const dpr = options.dpr ?? 2
      const pageBytes = Math.ceil(page.size.w * dpr) * Math.ceil(page.size.h * dpr) * 4
      const conditionalFormatFormulas = await prepared.prepareConditionalPage?.(page)
      assertSheetPrintTask(options)
      if (!Number.isFinite(dpr) || dpr < 1 || dpr > 4 || pageBytes * 4 + encodedBytes + decodedBytes > totalMaximum - prepared.estimatedWorkingBytes) throw new SheetPrintError('SHEET_PRINT_LIMIT', '打印页面光栅、已解码页面和编码结果超过内存预算。')
      const product = createSheetPrintPageScene(prepared, page, { ...options, watermarkPixelRatio: dpr, watermarkCanvas, watermarkVersion: index + 1, conditionalFormatFormulas })
      let blob: Blob
      try {
        if (pageBytes * 4 + encodedBytes + decodedBytes > totalMaximum - prepared.estimatedWorkingBytes) {
          throw new SheetPrintError('SHEET_PRINT_LIMIT', '黑白打印图像和页面光栅超过内存预算。')
        }
        surface.resize(page.size.w, page.size.h, dpr); surface.render(product.scene)
        // Capture this frame before yielding: the WebGPU presentation texture
        // can expire at the next rendering opportunity. Page encoding is async,
        // and the per-page yield below still services cancellation and input.
        blob = await waitSheetPrint(canvasBlob(surface.canvas, options), options)
      } finally { product.dispose(); watermarkCanvas.width = watermarkCanvas.height = 1; surface?.resize(1, 1, 1) }
      encodedBytes += blob.size
      if (encodedBytes + decodedBytes + pageBytes > totalMaximum - prepared.estimatedWorkingBytes) throw new SheetPrintError('SHEET_PRINT_LIMIT', '打印编码结果和已解码页面超过内存预算。')
      const url = URL.createObjectURL(blob); urls.push(url)
      const section = target.createElement('section'), image = target.createElement('img')
      section.className = 'office-print-page'; section.style.width = `${page.size.w}px`; section.style.height = `${page.size.h}px`
      section.style.setProperty('page', sizes.get(`${page.size.w}:${page.size.h}`)!)
      image.alt = `${page.sheetName} 第${page.sheetNumber}页`; image.src = url; section.appendChild(image); target.body.appendChild(section)
      await waitSheetPrint(image.decode(), options); assertSheetPrintTask(options)
      decodedBytes += pageBytes
      options.onProgress?.('render', index + 1, prepared.plan.pages.length); await yieldSheetPrint(options)
    }
    await waitSheetPrint(target.fonts.ready, options); await yieldSheetPrint(options)
    surface.dispose(); surface = undefined; surfaceHost.remove()
    options.beforePrint?.(); assertSheetPrintTask(options)
    output.addEventListener('afterprint', dispose, { once: true }); printing = true
    output.focus(); output.print()
    // Some engines omit afterprint. Keep the frame alive for their system dialog;
    // the owning job's abort/unmount also releases it immediately.
    if (!released) closeTimer = setTimeout(dispose, 300000)
    return true // Browser dialog invoked, never proof of a physical print/PDF save.
  } catch (error) { dispose(); throw error }
  finally { surface?.dispose(); surface = undefined; surfaceHost.remove(); if (!printing) dispose() }
}
