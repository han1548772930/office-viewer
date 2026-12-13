import { vi } from 'vitest'
import { nextTick } from 'vue'
import type { PdfRenderedPage } from '../../src/features/pdf/pdf-native-client.ts'

export function pdfRasterFixture() {
  vi.stubGlobal('ImageData', class {
    readonly data: Uint8ClampedArray
    readonly width: number
    readonly height: number
    constructor(data: Uint8ClampedArray, width: number, height: number) {
      this.data = data; this.width = width; this.height = height
    }
  })
  const canvases: HTMLCanvasElement[] = [], writes: Uint8ClampedArray[] = []
  const document = { createElement: vi.fn((tag: string) => {
    if (tag !== 'canvas') throw new Error('Expected only a Canvas backing store.')
    const canvas = { width: 0, height: 0, getContext: () => ({ putImageData: (image: ImageData) => writes.push(image.data) }) } as unknown as HTMLCanvasElement
    canvases.push(canvas)
    return canvas
  }) } as unknown as Document
  const image = (value: number): PdfRenderedPage => ({ width: 3, height: 2, pixels: new Uint8Array(24).fill(value) })
  return { document, canvases, writes, image }
}

export function deferredPdfRaster() {
  let resolve!: (value: PdfRenderedPage) => void, reject!: (reason: unknown) => void
  const promise = new Promise<PdfRenderedPage>((accept, refuse) => { resolve = accept; reject = refuse })
  return { promise, resolve, reject }
}

export async function settlePdfRaster(): Promise<void> {
  for (let turn = 0; turn < 8; turn++) await Promise.resolve()
  await nextTick()
}
