import { createRenderSurface } from '../../../rendering/createRenderSurface'
import type { RenderSurface } from '../../../rendering/contracts'
import { DocumentPrintPageRasterOwner } from './document-print-scene'
import { assertDocumentPrintTask, DocumentPrintError, waitForDocumentPrint, yieldDocumentPrint } from './document-print-task'
import { assertDocumentPrintPages } from './document-print-permissions'
import type { PreparedDocumentPrint } from './document-print-preparation'

function canvasBlob(canvas: HTMLCanvasElement, prepared: PreparedDocumentPrint): Promise<Blob> {
  return waitForDocumentPrint(new Promise<Blob>((resolve, reject) => canvas.toBlob(blob => {
    if (blob) resolve(blob); else reject(new DocumentPrintError('DOC_PRINT_ENCODING', '无法编码文档打印页面。'))
  }, 'image/png')), prepared.options)
}
/** Same Canvas scene, preferred WebGPU and Canvas2D fallback. The isolated
 * frame contains finished page images, never editor DOM or input controls. */
export async function outputDocumentPrint(prepared: PreparedDocumentPrint): Promise<boolean> {
  const options = prepared.options, host = options.hostDocument ?? document
  assertDocumentPrintTask(options)
  if (prepared.outputAction !== 'print') throw new DocumentPrintError('DOC_PRINT_INVALID_SETTINGS', '系统打印需要已授权的打印任务。')
  const frame = host.createElement('iframe'), surfaceHost = host.createElement('div'), grayscale = host.createElement('canvas'), urls: string[] = []
  const rasters = new DocumentPrintPageRasterOwner(host)
  let surface: RenderSurface | undefined, disposed = false, closeTimer: ReturnType<typeof setTimeout> | undefined
  let completePrint: ((invoked: boolean) => void) | undefined, invoked = false
  const dispose = () => {
    if (disposed) return; disposed = true
    if (closeTimer) clearTimeout(closeTimer)
    options.signal?.removeEventListener('abort', dispose); frame.contentWindow?.removeEventListener('afterprint', dispose)
    surface?.dispose(); surfaceHost.remove(); rasters.dispose(); grayscale.width = grayscale.height = 1
    for (const url of urls) URL.revokeObjectURL(url)
    frame.remove(); completePrint?.(invoked)
  }
  frame.title = `${prepared.model.name} — 打印`; frame.setAttribute('aria-hidden', 'true')
  Object.assign(frame.style, { position: 'fixed', width: '1px', height: '1px', right: '0', bottom: '0', border: '0', opacity: '0', pointerEvents: 'none' })
  Object.assign(surfaceHost.style, { position: 'fixed', left: '-100000px', top: '0', width: '1px', height: '1px', pointerEvents: 'none' })
  options.signal?.addEventListener('abort', dispose, { once: true })
  try {
    host.body.append(surfaceHost, frame)
    const output = frame.contentWindow, target = frame.contentDocument
    if (!output || !target) throw new DocumentPrintError('DOC_PRINT_FRAME', '无法创建文档打印页面。')
    target.open(); target.write('<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"></head><body></body></html>'); target.close()
    target.title = prepared.model.name
    const styles = ['html,body{margin:0;padding:0;background:#fff}*{box-sizing:border-box}.office-print-page{display:block;overflow:hidden;break-after:page;page-break-after:always}.office-print-page:last-child{break-after:auto;page-break-after:auto}.office-print-page img{display:block;width:100%;height:100%}@media print{html,body{-webkit-print-color-adjust:exact;print-color-adjust:exact}}']
    const sizes = new Map<string, string>()
    for (const page of prepared.pages) {
      const key = `${page.width}:${page.height}`
      if (!sizes.has(key)) { const name = `office_doc_paper_${sizes.size}`; sizes.set(key, name); styles.push(`@page ${name}{size:${page.width}px ${page.height}px;margin:0}`) }
    }
    const first = prepared.pages[0]!
    styles.push(`@page{size:${first.width}px ${first.height}px;margin:0}`)
    const style = target.createElement('style'); style.textContent = styles.join('\n'); target.head.appendChild(style)
    // A late backend initialization must release its owner even if the wait was cancelled.
    const initializing = createRenderSurface(surfaceHost, { preferredBackend: 'webgpu' }).then(value => {
      if (disposed || options.signal?.aborted) { value.dispose(); throw new DocumentPrintError('CANCELLED', '打印画布已取消。') }
      return value
    })
    surface = await waitForDocumentPrint(initializing, options)
    let encodedBytes = 0, decodedPageBytes = 0, count = 0
    const maximum = options.maxWorkingBytes ?? 256 * 1024 * 1024, total = prepared.pages.length * prepared.settings.copies
    for (let copy = 0; copy < prepared.settings.copies; copy++) for (const page of prepared.pages) {
      assertDocumentPrintTask(options)
      const dpr = prepared.settings.dpr, cssBytes = Math.ceil(page.width) * Math.ceil(page.height) * 4
      const pageBytes = Math.ceil(page.width * dpr) * Math.ceil(page.height * dpr) * 4
      // This admits known buffers together; browser/font/GPU allocation overhead
      // still requires the deferred physical memory measurements.
      const reservedBytes = prepared.residentBytes * 2 + pageBytes * 4 + cssBytes * 5 + encodedBytes + decodedPageBytes
      if (reservedBytes > maximum) throw new DocumentPrintError('DOC_PRINT_MEMORY_LIMIT', '打印页面、媒体或输出缓存超过工作内存预算。')
      await rasters.preparePage(prepared, page, Math.floor((maximum - reservedBytes) / 2))
      if (reservedBytes + rasters.estimatedBytes * 2 > maximum) throw new DocumentPrintError('DOC_PRINT_MEMORY_LIMIT', '打印图形、页面与输出缓存超过工作内存预算。')
      const scene = rasters.scene(prepared, page)
      if (reservedBytes + rasters.estimatedBytes * 2 > maximum) throw new DocumentPrintError('DOC_PRINT_MEMORY_LIMIT', '打印字形、图形与页面超过工作内存预算。')
      assertDocumentPrintTask(options)
      surface.resize(page.width, page.height, dpr); surface.render(scene)
      // Start reading back the submitted WebGPU frame in this task. Its
      // presentation texture can expire before the next task resumes.
      let source = surface.canvas
      if (prepared.settings.color === 'grayscale') {
        grayscale.width = source.width; grayscale.height = source.height
        const context = grayscale.getContext('2d')
        if (!context) throw new DocumentPrintError('DOC_PRINT_CANVAS', '无法创建灰度打印画布。')
        context.filter = 'grayscale(1)'; context.drawImage(source, 0, 0); source = grayscale
      }
      const blob = await canvasBlob(source, prepared)
      rasters.clear(); grayscale.width = grayscale.height = 1
      encodedBytes += blob.size; decodedPageBytes += pageBytes
      if (prepared.residentBytes * 2 + encodedBytes + decodedPageBytes > maximum) throw new DocumentPrintError('DOC_PRINT_MEMORY_LIMIT', '打印编码与已解码页面超过工作内存预算。')
      const url = URL.createObjectURL(blob); urls.push(url)
      const section = target.createElement('section'), image = target.createElement('img')
      section.className = 'office-print-page'; section.style.width = `${page.width}px`; section.style.height = `${page.height}px`
      section.style.setProperty('page', sizes.get(`${page.width}:${page.height}`)!)
      section.dataset.physicalPage = String(page.index + 1); section.dataset.logicalPage = String(page.pageNumber)
      image.alt = `${prepared.model.name} 第${page.index + 1}页`; image.src = url; section.appendChild(image); target.body.appendChild(section)
      await waitForDocumentPrint(image.decode(), options)
      options.onProgress?.('render', ++count, total); await yieldDocumentPrint(options)
    }
    surface.dispose(); surface = undefined; surfaceHost.remove(); rasters.dispose()
    const context = options.permission ?? { documentId: prepared.model.id ?? '', userId: 'local-user' }
    assertDocumentPrintPages(prepared.model, prepared.layout, prepared.pages, context)
    options.beforePrint?.(); assertDocumentPrintTask(options)
    const closed = new Promise<boolean>(resolve => { completePrint = resolve })
    output.addEventListener('afterprint', dispose, { once: true }); prepared.beginPrint(); invoked = true
    output.focus(); output.print()
    if (!disposed) closeTimer = setTimeout(dispose, 300_000)
    return await closed // Browser dialog invoked; physical print/PDF save is not observable here.
  } catch (error) { dispose(); throw error }
  finally { dispose() }
}
