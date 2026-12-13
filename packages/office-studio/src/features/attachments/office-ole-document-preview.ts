import type { OfficeStudio } from '../../api/office-studio'
import type { DocumentModel } from '../../domain/model'
import { normalizeOfficeOleFile, type OfficeOleFile } from '../../domain/office-ole-attachment'
import { createRenderSurface } from '../../rendering/createRenderSurface'
import { prepareDocumentPrint } from '../document/printing/document-print-preparation'
import { DocumentPrintPageRasterOwner } from '../document/printing/document-print-scene'
import { waitForDocumentPrint } from '../document/printing/document-print-task'
import { officeOleBase64, officeOleDigest } from './office-ole-io'

const MAX_WORKING_BYTES = 64 * 1024 * 1024
const MAX_PRESENTATION_BYTES = 3 * 1024 * 1024

export async function documentOlePngPresentation(child: OfficeStudio, model: DocumentModel, signal: AbortSignal,
  isCurrent: () => boolean, mimeType: 'image/png' | 'image/jpeg' | 'image/webp' = 'image/png'): Promise<OfficeOleFile | undefined> {
  const unitId = model.id
  if (!unitId || typeof document === 'undefined') return undefined
  child.assertCanExportDocument(unitId)
  const prepared = await prepareDocumentPrint(model, {
    settings: { scope: 'current', currentPage: 1, dpr: 1 }, signal, deadline: performance.now() + 15_000, isCurrent,
    maxWorkingBytes: MAX_WORKING_BYTES, chartThemes: child.chartThemes,
    permission: { documentId: unitId, userId: child.currentUserId, permissionAdminUserId: child.permissionAdminUserId },
    computeClientFactory: options => child.createComputeClient(options),
    mathWorkerFactory: () => child.createAuxiliaryWorker('documentMath', unitId),
    paginationWorkerFactory: () => child.createAuxiliaryWorker('documentPagination', unitId),
  })
  const rasters = new DocumentPrintPageRasterOwner(document)
  const host = document.createElement('div')
  Object.assign(host.style, { position: 'fixed', left: '-100000px', top: '0', width: '1px', height: '1px', pointerEvents: 'none' })
  let surface: Awaited<ReturnType<typeof createRenderSurface>> | undefined
  let released = false
  try {
    const page = prepared.pages[0]!
    const rasterBudget = Math.floor(MAX_WORKING_BYTES - prepared.residentBytes * 2 - Math.ceil(page.width) * Math.ceil(page.height) * 36)
    if (rasterBudget <= 0) return undefined
    await rasters.preparePage(prepared, page, Math.floor(rasterBudget / 2))
    const scene = rasters.scene(prepared, page)
    if (rasters.estimatedBytes * 2 > rasterBudget) return undefined
    document.body.append(host)
    const initializing = createRenderSurface(host, { preferredBackend: 'webgpu' }).then(value => {
      if (released) value.dispose()
      return value
    })
    surface = await waitForDocumentPrint(initializing, prepared.options)
    surface.resize(page.width, page.height, 1)
    surface.render(scene)
    const blob = await waitForDocumentPrint(new Promise<Blob | null>(resolve => surface!.canvas.toBlob(resolve, mimeType)), prepared.options)
    if (!blob || blob.type !== mimeType || !blob.size || blob.size > MAX_PRESENTATION_BYTES) return undefined
    const bytes = new Uint8Array(await waitForDocumentPrint(blob.arrayBuffer(), prepared.options))
    const sha256 = await officeOleDigest(bytes)
    signal.throwIfAborted()
    return normalizeOfficeOleFile({ name: mimeType === 'image/jpeg' ? 'document-preview.jpg' : mimeType === 'image/webp' ? 'document-preview.webp' : 'document-preview.png', mimeType, size: bytes.byteLength, sha256,
      dataBase64: officeOleBase64(bytes) })
  } finally {
    released = true
    surface?.dispose(); host.remove(); rasters.dispose(); prepared.dispose()
  }
}
