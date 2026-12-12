import { expect, test } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

declare global {
  interface Window { pdfOutputReads: Array<{ backend: string | undefined; sameTask: boolean }> }
}

for (const mode of ['workbook', 'document-color', 'document-grayscale'] as const) {
  test(`${mode} exports the submitted WebGPU image into the PDF`, async ({ page }) => {
    await page.addInitScript(() => {
      window.pdfOutputReads = []
      if (typeof GPUCanvasContext === 'undefined' || typeof GPUQueue === 'undefined') return

      const currentFrames = new WeakMap<HTMLCanvasElement, { available: boolean }>()
      const copiedFrames = new WeakMap<HTMLCanvasElement, Window['pdfOutputReads'][number]>()
      let submittedCanvas: HTMLCanvasElement | undefined
      const isPdfSurface = (canvas: HTMLCanvasElement) =>
        canvas.dataset.renderSurface === 'true' && canvas.parentElement?.style.left === '-100000px'
      const currentRead = (canvas: HTMLCanvasElement) => ({
        backend: canvas.dataset.renderBackend,
        sameTask: currentFrames.get(canvas)?.available === true,
      })

      const getTexture = GPUCanvasContext.prototype.getCurrentTexture
      GPUCanvasContext.prototype.getCurrentTexture = function (this: GPUCanvasContext) {
        const texture = getTexture.call(this)
        if (this.canvas instanceof HTMLCanvasElement && isPdfSurface(this.canvas)) submittedCanvas = this.canvas
        return texture
      }

      const submit = GPUQueue.prototype.submit
      GPUQueue.prototype.submit = function (this: GPUQueue, commandBuffers) {
        submit.call(this, commandBuffers)
        if (!submittedCanvas) return
        const frame = { available: true }
        currentFrames.set(submittedCanvas, frame)
        submittedCanvas = undefined
        // The production yield is a timer. Queue this marker at submit so a
        // later timer cannot pass even when Chromium retains the frame.
        setTimeout(() => { frame.available = false }, 0)
      }

      const drawImage = CanvasRenderingContext2D.prototype.drawImage
      CanvasRenderingContext2D.prototype.drawImage = function (this: CanvasRenderingContext2D, source, ...args: number[]) {
        if (source instanceof HTMLCanvasElement && isPdfSurface(source)) copiedFrames.set(this.canvas, currentRead(source))
        Reflect.apply(drawImage, this, [source, ...args])
      }

      const encode = HTMLCanvasElement.prototype.toBlob
      HTMLCanvasElement.prototype.toBlob = function (callback, type, quality) {
        if (type === 'image/jpeg') window.pdfOutputReads.push(copiedFrames.get(this) ?? currentRead(this))
        return encode.call(this, callback, type, quality)
      }
    })
    await page.goto('/')
    test.skip(!(await page.evaluate(() => Boolean(navigator.gpu))), 'This browser does not expose WebGPU')
    await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeVisible()

    const pages = await evaluateWorkbench(page, async ({ officeAPI }, mode) => {
      let unitId: string
      if (mode === 'workbook') {
        const workbook = officeAPI.createWorkbook({ id: 'pdf-frame-sheets', name: 'PDF Sheets frame' })
        workbook.getActiveSheet()!.getRange('A1:C3').setBackground('#e61725')
        unitId = workbook.getId()
      } else {
        const document = officeAPI.createDocument({
          id: 'pdf-frame-docs', name: 'PDF Docs frame', kind: 'document', modified: false, wordCount: 0,
          page: { width: 440, height: 340, marginTop: 32, marginRight: 32, marginBottom: 32, marginLeft: 32 },
          blocks: [{ id: 'body', type: 'paragraph', level: 0, metadata: {},
            style: { align: 'left', indent: 0, lineHeight: 1.2, spaceBefore: 0, spaceAfter: 0 },
            runs: [{ id: 'red', text: 'PDF FRAME', fontSize: 44, fontFamily: 'Arial',
              color: '#e61725', bold: true, italic: false, underline: false, strike: false }] }],
        })
        unitId = document.id
      }

      const file = await officeAPI.exportPdfAsync(unitId, { pdf: {
        dpr: 1,
        ...(mode === 'workbook' ? {} : { documentSettings: { color: mode === 'document-grayscale' ? 'grayscale' : 'color' } }),
      } })
      const bytes = new Uint8Array(await file.arrayBuffer()), pdf = new TextDecoder('latin1').decode(bytes)
      if (!pdf.startsWith('%PDF-')) throw new Error('Expected the PDF writer package')
      const pages = []
      for (const match of pdf.matchAll(/\/Filter \/DCTDecode \/Length (\d+) >>\nstream\n/g)) {
        const start = match.index + match[0].length
        const bitmap = await createImageBitmap(new Blob([bytes.slice(start, start + Number(match[1]))], { type: 'image/jpeg' }))
        const canvas = documentElementForImage(bitmap.width, bitmap.height)
        const context = canvas.getContext('2d')!
        try {
          context.drawImage(bitmap, 0, 0)
          const rgb = context.getImageData(0, 0, canvas.width, canvas.height).data
          let white = 0, dark = 0, red = 0, colored = 0
          for (let index = 0; index < rgb.length; index += 4) {
            const r = rgb[index]!, g = rgb[index + 1]!, b = rgb[index + 2]!
            const max = Math.max(r, g, b), min = Math.min(r, g, b)
            if (min >= 245) white++
            if (max < 190) dark++
            if (r >= 150 && r > g + 75 && r > b + 75) red++
            if (max - min > 12) colored++
          }
          pages.push({ white, dark, red, colored, size: canvas.width * canvas.height })
        } finally { bitmap.close(); canvas.width = canvas.height = 1 }
      }
      return pages

      function documentElementForImage(width: number, height: number) {
        const canvas = window.document.createElement('canvas')
        canvas.width = width
        canvas.height = height
        return canvas
      }
    }, mode)

    expect(await page.evaluate(() => window.pdfOutputReads)).toEqual([{ backend: 'webgpu', sameTask: true }])
    expect(pages).toHaveLength(1)
    const result = pages[0]!
    expect(result.white).toBeGreaterThan(result.size * 0.5)
    if (mode === 'document-grayscale') {
      expect(result.dark).toBeGreaterThan(300)
      expect(result.colored).toBe(0)
    } else {
      expect(result.red).toBeGreaterThan(300)
    }
  })
}

test('Docs printed links and searchable text survive a native PDF reopen', async ({ page }) => {
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeVisible()
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const doc = officeAPI.createDocument({ id: 'pdf-print-semantics', name: 'Printed links', kind: 'document', modified: false, wordCount: 1,
      page: { width: 440, height: 340, marginTop: 32, marginRight: 32, marginBottom: 32, marginLeft: 32 },
      blocks: [{ id: 'body', type: 'paragraph', level: 0, metadata: {},
        style: { align: 'left', indent: 0, lineHeight: 1.2, spaceBefore: 0, spaceAfter: 0 },
        runs: [{ id: 'url', text: 'Lookup', href: 'https://example.org/', fontSize: 16, fontFamily: 'Arial',
          color: '#111111', bold: false, italic: false, underline: true, strike: false }] }] })
    const file = await officeAPI.exportPdfAsync(doc.id, { pdf: { searchableText: true, hyperlinks: true, documentSettings: { copies: 2 } } })
    const pdf = await officeAPI.openPdf(file, { makeCurrent: false })
    return { links: pdf.getPages().map(item => pdf.getLinks(item.id).map(link => link.target)), hits: (await pdf.search('Lookup')).matches.length }
  }, undefined)
  expect(result.links).toHaveLength(2)
  for (const links of result.links) expect(links).toContainEqual({ kind: 'uri', url: 'https://example.org/' })
  expect(result.hits).toBe(2)
})
