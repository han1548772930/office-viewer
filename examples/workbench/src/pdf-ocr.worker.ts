import Tesseract from 'tesseract.js'
import { recognizedPdfLine } from './pdf-ocr-line'
import type { PdfOcrSpan } from '@office-studio/office-studio'

interface RecognitionRequest {
  png: Blob
  languages: string[]
  dpi: number
  assetRoot: string
}

const scope = self as unknown as {
  onmessage: ((event: MessageEvent<RecognitionRequest>) => void) | null
  postMessage(message: unknown): void
}
let engine: Promise<Tesseract.Worker> | undefined

scope.onmessage = ({ data }) => {
  void recognize(data).then(
    spans => scope.postMessage({ spans }),
    error => scope.postMessage({ error: error instanceof Error ? error.message : String(error) }),
  )
}

async function recognize({ png, languages, dpi, assetRoot }: RecognitionRequest): Promise<PdfOcrSpan[]> {
  const header = new DataView(await png.slice(0, 24).arrayBuffer())
  const width = header.getUint32(16), height = header.getUint32(20)
  if (header.getUint32(0) !== 0x89504e47 || header.getUint32(4) !== 0x0d0a1a0a || header.getUint32(8) !== 13
    || header.getUint32(12) !== 0x49484452 || !width || !height) throw new Error('Invalid PDF recognition image.')
  engine ??= new Promise((resolve, reject) => {
    void Tesseract.createWorker(languages, Tesseract.OEM.LSTM_ONLY, {
      workerPath: assetRoot + '/worker.min.js',
      corePath: assetRoot,
      langPath: assetRoot,
      workerBlobURL: false,
      cachePath: 'office-pdf-ocr-7.0.0',
      errorHandler: reject,
    }).then(async worker => {
      await worker.setParameters({ user_defined_dpi: String(dpi), tessedit_pageseg_mode: Tesseract.PSM.AUTO })
      resolve(worker)
    }).catch(reject)
  })
  const worker = await engine
  const { data } = await worker.recognize(png, {}, { text: false, blocks: true })
  const output: PdfOcrSpan[] = []
  let line = 0
  for (const block of data.blocks ?? []) {
    for (const paragraph of block.paragraphs) {
      for (const row of paragraph.lines) {
        const words: PdfOcrSpan[] = []
        for (const [order, word] of row.words.entries()) {
          const text = word.text.trim()
          const x = Math.max(0, word.bbox.x0) / width
          const y = Math.max(0, word.bbox.y0) / height
          const right = Math.min(width, word.bbox.x1) / width
          const bottom = Math.min(height, word.bbox.y1) / height
          if (!text || !(right > x && bottom > y)) continue
          if (words.length >= 4096) throw new RangeError('PDF recognition line exceeds its word budget.')
          words.push({
            text, x, y, width: right - x, height: bottom - y, line, order,
            ...(Number.isFinite(word.confidence) ? { confidence: Math.max(0, Math.min(1, word.confidence / 100)) } : {}),
          })
        }
        const runs = recognizedPdfLine(row.text, words)
        if (output.length + runs.length > 4096) throw new RangeError('PDF recognition page exceeds its span budget.')
        output.push(...runs)
        line++
      }
    }
  }
  return output
}
