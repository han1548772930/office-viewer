import type { OfficeStudio } from '../../api/office-studio'
import { createStudioAuxiliaryWorker, defaultAuxiliaryWorkerRequest } from '../../api/office-auxiliary-worker-service'
import { normalizeOfficeOleFile, type OfficeOleFile } from '../../domain/office-ole-attachment'
import { createWasmTaskControl, isWasmRecord, matchesWasmTaskControl } from '../../platform/wasm/task-protocol'
import { officeOleBase64, officeOleDigest } from './office-ole-io'
import { OLE_RASTER_BUDGET, OLE_RASTER_LIMIT, olePngSize, validOleRaster, validOleRasterMetrics, type OleRasterType } from './office-ole-preview-contract'

/** A dedicated transport can interrupt synchronous codecs on cancellation or host disposal. */
export async function convertOlePresentation(studio: OfficeStudio, unitId: string, revision: number, png: OfficeOleFile,
  mime: OleRasterType, signal: AbortSignal): Promise<OfficeOleFile> {
  signal.throwIfAborted()
  if (png.mimeType !== 'image/png' || !png.dataBase64 || png.dataBase64.length > 4 * 1024 * 1024 || !png.size || png.size > OLE_RASTER_LIMIT)
    throw new Error('附件预览来源无效。')
  const input = Uint8Array.from(atob(png.dataBase64), value => value.charCodeAt(0)), inputBytes = input.length
  if (inputBytes !== png.size) throw new Error('附件预览长度不匹配。')
  const size = olePngSize(input)
  const context = createWasmTaskControl('export', crypto.randomUUID(), unitId, revision, OLE_RASTER_BUDGET)
  const worker = createStudioAuxiliaryWorker(studio, defaultAuxiliaryWorkerRequest('officeOlePreview', unitId))
  let timer: ReturnType<typeof setTimeout> | undefined
  let abort: (() => void) | undefined
  let bytes: Uint8Array<ArrayBuffer>
  try {
    bytes = await new Promise<Uint8Array<ArrayBuffer>>((resolve, reject) => {
      abort = () => reject(signal.reason)
      signal.addEventListener('abort', abort, { once: true })
      signal.throwIfAborted()
      timer = setTimeout(() => reject(new Error('附件预览转换超时。')), 30000)
      worker.onerror = worker.onmessageerror = () => reject(new Error('附件预览 Worker 已关闭或传输失败。'))
      worker.onmessage = ({ data }: MessageEvent<unknown>) => {
        if (!isWasmRecord(data) || data.type !== 'success' || !matchesWasmTaskControl(data.context, context) || data.mime !== mime
          || !validOleRaster(data.bytes, mime, size) || !validOleRasterMetrics(data.metrics, inputBytes, data.bytes.length)) {
          reject(new Error('附件预览转换失败或返回数据不匹配。'))
          return
        }
        resolve(data.bytes)
      }
      worker.postMessage({ type: 'olePreview', context, input, mime,
        moduleUrl: new URL(import.meta.env.BASE_URL + 'wasm-writer/office_writer.js', window.location.href).href }, [input.buffer])
    })
  } finally {
    clearTimeout(timer)
    if (abort) signal.removeEventListener('abort', abort)
    worker.onmessage = worker.onerror = worker.onmessageerror = null
    worker.terminate()
  }
  signal.throwIfAborted()
  const sha256 = await officeOleDigest(bytes)
  signal.throwIfAborted()
  return normalizeOfficeOleFile({ name: `preview.${mime.slice(6).replace(/^x-/u, '')}`, mimeType: mime, size: bytes.length, sha256, dataBase64: officeOleBase64(bytes) })
}
