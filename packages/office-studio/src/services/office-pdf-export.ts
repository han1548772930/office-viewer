import type { DocumentModel, WorkbookModel } from '../domain/model.ts'
import type { ExportOptions } from './exportService.ts'
import type { ExportOutcome } from '../parser/export-contracts.ts'
import { WasmProtocolError, type WasmTaskControl } from '../platform/wasm/task-protocol.ts'
import { PdfPrintSemantics } from '../features/import-export/pdf/pdf-print-semantics.ts'
import { OfficePdfWriterClient } from '../features/import-export/pdf/pdf-writer-client.ts'
import { prepareDocumentPrint, type PreparedDocumentPrint } from '../features/document/printing/document-print-preparation.ts'
import { DocumentPrintPageRasterOwner } from '../features/document/printing/document-print-scene.ts'
import { waitForDocumentPrint, yieldDocumentPrint } from '../features/document/printing/document-print-task.ts'
import { prepareSheetPrint, type PreparedSheetPrint } from '../features/sheet-print/sheet-print-preparation.ts'
import { createSheetPrintPageScene } from '../features/sheet-print/sheet-print-scene.ts'
import { createSheetPrintSettings, normalizeSheetPrintSettings } from '../features/sheet-print/sheet-print-model.ts'
import { waitSheetPrint, yieldSheetPrint } from '../features/sheet-print/sheet-print-layout.ts'
import { createRenderSurface } from '../rendering/createRenderSurface.ts'
import type { RenderSurface } from '../rendering/contracts.ts'
import { normalizeOfficePdfOptions } from '../features/import-export/pdf/pdf-options.ts'
export type { OfficePdfOptions } from '../features/import-export/pdf/pdf-options.ts'

function encodePage(canvas: HTMLCanvasElement, check: () => void): Promise<Blob> {
  check()
  return new Promise((resolve, reject) => canvas.toBlob(blob => {
    try {
      check()
      if (!blob || blob.type !== 'image/jpeg') throw new WasmProtocolError('EXPORT_ENCODING_FAILED', '浏览器未生成完整 PDF 页面图像。')
      resolve(blob)
    } catch (error) { reject(error) }
  }, 'image/jpeg', 0.98))
}

/** PDF uses the same prepared page scene as print, including text, charts,
 * drawings, page stories and watermarks. The independent Rust writer produces
 * the file; no system dialog or external conversion service is involved. */
export async function exportOfficePdf(model: WorkbookModel | DocumentModel, options: ExportOptions, context: WasmTaskControl,
  deadline: number, check: () => void): Promise<ExportOutcome> {
  check()
  const requested = normalizeOfficePdfOptions(options.pdf ?? {}, model.kind), dpr = requested.dpr ?? requested.documentSettings?.dpr ?? 2
  const host = document, surfaceHost = host.createElement('div'), watermarkCanvas = host.createElement('canvas'), grayscale = host.createElement('canvas')
  Object.assign(surfaceHost.style, { position: 'fixed', left: '-100000px', top: '0', width: '1px', height: '1px', pointerEvents: 'none' })
  host.body.appendChild(surfaceHost)
  let surface: RenderSurface | undefined, writer: OfficePdfWriterClient | undefined, sheets: PreparedSheetPrint | undefined,
    docs: PreparedDocumentPrint | undefined, rasters: DocumentPrintPageRasterOwner | undefined, disposed = false
  const maximum = context.budget.maxWorkingBytes, semantics = new PdfPrintSemantics()
  const current = () => { check(); return !disposed }
  const admission = (resident: number, pageBytes: number, extra = 0) => {
    if (!Number.isSafeInteger(pageBytes) || pageBytes <= 0 || resident * 2 + pageBytes * 4 + (writer?.retainedBytes ?? 0) * 2 + extra + semantics.estimatedBytes * 2 > maximum) {
      throw new WasmProtocolError('WASM_MEMORY_LIMIT', 'PDF 页面、媒体和已写文件超过共同内存预算。')
    }
  }
  const progress = (pages: number, total: number) => { check(); options.onProgress?.({ stage: 'writing', message: `正在生成 PDF（${pages}/${total}）` }); check() }
  try {
    const initializing = createRenderSurface(surfaceHost, { preferredBackend: 'webgpu' }).then(value => {
      try { if (disposed) throw new WasmProtocolError('CANCELLED', 'PDF 画布所有者已释放。'); check(); return value }
      catch (error) { value.dispose(); throw error }
    })
    const common = { computeClientFactory: options.computeClientFactory,
      mathWorkerFactory: options.auxiliaryWorkers && (() => options.auxiliaryWorkers!('documentMath')),
      paginationWorkerFactory: options.auxiliaryWorkers && (() => options.auxiliaryWorkers!('documentPagination')),
      signal: options.signal, maxWorkingBytes: maximum, current }
    surface = await waitSheetPrint(initializing, common)
    writer = await OfficePdfWriterClient.create(context, model.name, { signal: options.signal, deadline, check,
      workerFactory: options.auxiliaryWorkers && (() => options.auxiliaryWorkers!('pdfWriter')) })
    const userId = options.userId ?? options.watermarkUser?.uid ?? 'local-user'
    if (model.kind === 'workbook') {
      const settings = normalizeSheetPrintSettings(requested.sheetSettings ?? model.printSettings ?? createSheetPrintSettings())
      // A conversion without a sheet selector exports the workbook's physical
      // pages; an explicit selector exports that sheet through the same plan.
      if (!requested.sheetSettings) settings.layout = { ...settings.layout, area: options.sheetId === undefined ? 'Workbook' : 'CurrentSheet', subUnitIds: [] }
      sheets = await prepareSheetPrint(model, settings, { ...common, defaultNoteSize: options.defaultNoteSize, activeSheetId: options.sheetId ?? model.activeSheetId,
        formulaWorkerFactory: options.auxiliaryWorkers && (() => options.auxiliaryWorkers!('formulaExpressions')),
        selections: requested.selections, userId, user: options.watermarkUser, locale: options.locale, modelRevision: context.baseRevision,
        chartThemes: options.chartThemes, onProgress: (stage, completed, total) => {
          check(); options.onProgress?.({ stage: 'loading', message: `正在准备 PDF ${stage}（${completed}/${total}）` }); check()
        } })
      for (const [index, page] of sheets.plan.pages.entries()) {
        check()
        const pageBytes = Math.ceil(page.size.w * dpr) * Math.ceil(page.size.h * dpr) * 4
        const conditionalFormatFormulas = await sheets.prepareConditionalPage?.(page)
        check()
        admission(sheets.estimatedWorkingBytes, pageBytes)
        const product = createSheetPrintPageScene(sheets, page, { ...common, watermarkCanvas, watermarkPixelRatio: dpr, watermarkVersion: index + 1, conditionalFormatFormulas })
        try {
          // Monochrome drawing sources are retained only after scene creation.
          admission(sheets.estimatedWorkingBytes, pageBytes)
          surface.resize(page.size.w, page.size.h, dpr)
          semantics.collect(product.scene, page.size.w, page.size.h, requested)
          surface.render(product.scene)
          // Capture the submitted WebGPU frame before the browser can present and recycle it.
          const blob = await waitSheetPrint(encodePage(surface.canvas, check), common)
          admission(sheets.estimatedWorkingBytes, pageBytes, blob.size * 3)
          const bytes = new Uint8Array(await waitSheetPrint(blob.arrayBuffer(), common))
          await writer.append({ width: page.size.w, height: page.size.h, pixelWidth: surface.canvas.width, pixelHeight: surface.canvas.height }, bytes)
          progress(index + 1, sheets.plan.pages.length)
        } finally { product.dispose(); surface.resize(1, 1, 1); watermarkCanvas.width = watermarkCanvas.height = 1 }
        await yieldSheetPrint(common)
      }
    } else {
      docs = await prepareDocumentPrint(model, { signal: options.signal, deadline, maxWorkingBytes: maximum, isCurrent: current, hostDocument: host,
        computeClientFactory: options.computeClientFactory,
        mathWorkerFactory: options.auxiliaryWorkers && (() => options.auxiliaryWorkers!('documentMath')),
        paginationWorkerFactory: options.auxiliaryWorkers && (() => options.auxiliaryWorkers!('documentPagination')),
        selection: requested.documentSelection, listSelectionRanges: requested.listSelectionRanges, selectionHost: requested.selectionHost,
        drawingSelection: requested.drawingSelection?.map(({ kind, id }) => ({ kind, id })),
        drawingInstances: requested.drawingSelection && new Map(requested.drawingSelection.flatMap(({ kind, id, instance }) =>
          instance ? [[`${kind}:${id}`, instance] as const] : [])),
        settings: { ...requested.documentSettings, dpr }, permission: { documentId: model.id ?? context.unitId, userId },
        user: options.watermarkUser, instanceWatermark: options.instanceDocumentWatermark, chartThemes: options.chartThemes,
        onProgress: (stage, completed, total) => { check(); options.onProgress?.({ stage: 'loading', message: `正在准备 PDF ${stage}（${completed}/${total}）` }); check() } }, 'export')
      rasters = new DocumentPrintPageRasterOwner(host)
      let count = 0
      for (let copy = 0; copy < docs.settings.copies; copy++) for (const page of docs.pages) {
        check()
        const cssBytes = Math.ceil(page.width) * Math.ceil(page.height) * 4,
          pageBytes = Math.ceil(page.width * dpr) * Math.ceil(page.height * dpr) * 4
        admission(docs.residentBytes, pageBytes, cssBytes * 5)
        const remaining = maximum - docs.residentBytes * 2 - pageBytes * 4 - cssBytes * 5 - writer.retainedBytes * 2
        await rasters.preparePage(docs, page, Math.floor(remaining / 2))
        admission(docs.residentBytes + rasters.estimatedBytes, pageBytes, cssBytes * 5)
        const scene = rasters.scene(docs, page)
        admission(docs.residentBytes + rasters.estimatedBytes, pageBytes, cssBytes * 5)
        surface.resize(page.width, page.height, dpr)
        semantics.collect(scene, page.width, page.height, requested)
        surface.render(scene)
        // Both the grayscale copy and direct JPEG capture read the current frame.
        let source = surface.canvas
        if (docs.settings.color === 'grayscale') {
          grayscale.width = source.width; grayscale.height = source.height
          const drawing = grayscale.getContext('2d')
          if (!drawing) throw new WasmProtocolError('EXPORT_CANVAS_FAILED', '无法创建灰度 PDF 页面。')
          drawing.filter = 'grayscale(1)'; drawing.drawImage(source, 0, 0); source = grayscale
        }
        const blob = await waitForDocumentPrint(encodePage(source, check), docs.options)
        admission(docs.residentBytes + rasters.estimatedBytes, pageBytes, cssBytes * 5 + blob.size * 3)
        const bytes = new Uint8Array(await waitForDocumentPrint(blob.arrayBuffer(), docs.options))
        await writer.append({ width: page.width, height: page.height, pixelWidth: source.width, pixelHeight: source.height }, bytes)
        rasters.clear(); grayscale.width = grayscale.height = 1; surface.resize(1, 1, 1)
        progress(++count, docs.pages.length * docs.settings.copies); await yieldDocumentPrint(docs.options)
      }
    }
    check(); const outcome = await writer.finish(); check()
    sheets?.dispose(); sheets = undefined; docs?.dispose(); docs = undefined; rasters?.dispose(); rasters = undefined
    surface.dispose(); surface = undefined
    return await semantics.apply(outcome, () => options.auxiliaryWorkers?.('pdfNative')
      ?? new Worker(new URL('../features/pdf/pdf-native.worker.ts', import.meta.url), { type: 'module', name: 'office-pdf-native' }), options.signal, deadline, check, requested, model.name)
  } finally {
    disposed = true; writer?.dispose(); surface?.dispose(); sheets?.dispose(); docs?.dispose(); rasters?.dispose()
    surfaceHost.remove(); watermarkCanvas.width = watermarkCanvas.height = grayscale.width = grayscale.height = 1
  }
}
