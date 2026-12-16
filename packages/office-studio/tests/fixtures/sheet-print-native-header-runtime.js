import { parseOfficeFile, resetParser } from '../../src/services/wasmAdapter.ts'
import { exportOfficeModel, resetOfficeWriter } from '../../src/services/exportService.ts'
import { prepareSheetPrint } from '../../src/features/sheet-print/sheet-print-preparation.ts'
import { createSheetPrintPageScene } from '../../src/features/sheet-print/sheet-print-scene.ts'
import { outputSheetPrint } from '../../src/features/sheet-print/sheet-print-output.ts'
import { createRenderSurface } from '../../src/rendering/createRenderSurface.ts'
import { unresolvedSheetPrintSource } from '../../src/features/sheet-print/sheet-print-office-source.ts'

let model, prepared, surface
const copy = value => JSON.parse(JSON.stringify(value)), captures = []
const observer = new MutationObserver(() => {
  for (const frame of document.querySelectorAll('iframe')) if (!frame.dataset.intercepted) {
    frame.dataset.intercepted = 'true'
    frame.contentWindow.print = () => {
      const pages = [...frame.contentDocument.querySelectorAll('.office-print-page img')].map(image => {
        const canvas = document.createElement('canvas'); canvas.width = image.naturalWidth; canvas.height = image.naturalHeight
        const context = canvas.getContext('2d'); context.drawImage(image, 0, 0)
        const pixels = context.getImageData(0, 0, canvas.width, Math.ceil(canvas.height / 4)).data
        let ink = 0, green = 0
        for (let n = 0; n < pixels.length; n += 4) {
          if (pixels[n + 3] > 0 && pixels[n] + pixels[n + 1] + pixels[n + 2] < 600) ink++
          if (pixels[n + 3] > 0 && pixels[n + 1] > 120 && pixels[n] < 70) green++
        }
        canvas.width = canvas.height = 1
        return { ink, green, width: image.naturalWidth, height: image.naturalHeight }
      })
      captures.push(pages); frame.contentWindow.dispatchEvent(new Event('afterprint'))
    }
  }
}); observer.observe(document.body, { childList: true })
const release = () => { surface?.dispose(); surface = undefined; prepared?.dispose(); prepared = undefined }
window.nativeHeaderFixture = {
  async load(bytes, fileName) {
    release()
    const imported = await parseOfficeFile(new File([new Uint8Array(bytes)], fileName), { unitId: 'native-header-browser' })
    if (imported.kind !== 'workbook') throw new Error('Expected workbook')
    model = imported.model
    const sheet = model.sheets[0]
    return { source: copy(sheet.metadata.printOfficeSource), unresolved: unresolvedSheetPrintSource(model, sheet.id, model.printSettings) }
  },
  async prepareOriginal() {
    release()
    prepared = await prepareSheetPrint(model, model.printSettings)
    return prepared.plan.pages.length
  },
  async prepare(threePages = false) {
    release()
    const settings = copy(model.printSettings), sheet = model.sheets[0], perSheet = settings.sheets[sheet.id]
    perSheet.printAreas = [{ startRow: 0, endRow: threePages ? 8 : 30, startCol: 0, endCol: threePages ? 4 : 10 }]
    perSheet.layout = { ...perSheet.layout, scale: threePages ? 'FitWidth' : 'FitPage', freeze: [], ...(threePages ? { pageSizeCustom: { w: 600, h: 800 } } : {}) }
    if (threePages) { perSheet.rowBreaks = [3, 6]; perSheet.columnBreaks = []; delete perSheet.repeatRows; delete perSheet.repeatColumns }
    model.printSettings = settings
    prepared = await prepareSheetPrint(model, settings)
    return { pages: prepared.plan.pages.length, header: copy(prepared.nativeHeaders.get(sheet.id)?.header), bytes: prepared.estimatedWorkingBytes }
  },
  async render(backend, index) {
    surface?.dispose()
    const page = prepared.plan.pages[index], product = createSheetPrintPageScene(prepared, page)
    surface = await createRenderSurface(document.querySelector('#preview'), { preferredBackend: backend })
    surface.resize(page.size.w, page.size.h, 1.25)
    // Read the submitted canvas in the same task; a WebGPU presentation texture
    // is not a persistent readback buffer after subsequent animation frames.
    surface.render(product.scene)
    const canvas = document.createElement('canvas'); canvas.width = surface.canvas.width; canvas.height = surface.canvas.height
    const context = canvas.getContext('2d'); context.drawImage(surface.canvas, 0, 0)
    const pictures = product.scene.commands.filter(command => command.kind === 'image').map(command => {
      const x = Math.max(0, Math.floor(command.x * 1.25)), y = Math.max(0, Math.floor(command.y * 1.25)), w = Math.min(canvas.width - x, Math.floor(command.width * 1.25)), h = Math.min(canvas.height - y, Math.floor(command.height * 1.25))
      const pixels = context.getImageData(x, y, w, h).data
      let ink = 0, red = 0, green = 0
      for (let n = 0; n < pixels.length; n += 4) {
        if (pixels[n + 3] > 0 && pixels[n] + pixels[n + 1] + pixels[n + 2] < 600) ink++
        if (pixels[n + 3] > 0 && pixels[n] > 150 && pixels[n + 1] < 70) red++
        if (pixels[n + 3] > 0 && pixels[n + 1] > 120 && pixels[n] < 70) green++
      }
      return { x: command.x, y: command.y, width: command.width, height: command.height, ink, red, green }
    })
    const textCommands = product.scene.commands.filter(command => command.kind === 'text')
    const result = { backend: surface.canvas.dataset.renderBackend, pictures, texts: textCommands.map(command => command.text),
      textLayout: textCommands.map(({ text, font, clip, x, y }) => ({ text, font, clip, x, y })) }
    product.dispose(); canvas.width = canvas.height = 1
    return result
  },
  async output() { await outputSheetPrint(prepared, { dpr: 1 }); return copy(captures.at(-1)) },
  async exportBytes() { return [...new Uint8Array((await exportOfficeModel('workbook', model)).bytes)] },
  async roundtrip() {
    release()
    const written = await exportOfficeModel('workbook', model), parsed = await parseOfficeFile(new File([written.bytes], 'header-reopened.xlsx'), { unitId: 'header-reopened' })
    if (parsed.kind !== 'workbook') throw new Error('Expected reopened workbook')
    model = parsed.model
    prepared = await prepareSheetPrint(model, model.printSettings)
    return { bytes: written.bytes.length, header: copy(prepared.nativeHeaders.get(model.sheets[0].id)?.header), source: copy(model.sheets[0].metadata.printOfficeSource.native) }
  },
  dispose() { release(); resetParser(); resetOfficeWriter(); observer.disconnect(); return { frames: document.querySelectorAll('iframe').length, canvases: document.querySelectorAll('#preview canvas').length } },
}
window.addEventListener('pagehide', () => window.nativeHeaderFixture.dispose(), { once: true })
