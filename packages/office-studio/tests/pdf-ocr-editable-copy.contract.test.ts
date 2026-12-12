import { expect, test } from 'vitest'
import { editablePdfPagesFromOcr } from '../src/features/pdf/pdf-ocr-editable-copy.ts'
import { preparePdfOcrPage, type PdfOcrSpan } from '../src/features/pdf/pdf-ocr-model.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'

test('editable OCR keeps page order, rotated geometry and text in independently editable PDF objects', () => {
  const page = { id: 'scan-1', sourceIndex: 0, width: 600, height: 800, rotation: 90 } satisfies PdfPage
  const word = (text: string, order: number, x: number, line = 0): PdfOcrSpan => ({
    text, x, y: .2 + line * .05, width: .15, height: .03, line, order,
  })
  const recognized = preparePdfOcrPage([
    word('世界', 1, .3), word('你好', 0, .1), word('Invoice', 0, .1, 1), word('001', 1, .3, 1),
  ], 0, 90, { bytes: 0, spans: 0 })
  const output = editablePdfPagesFromOcr([page, { ...page, id: 'scan-2', sourceIndex: 1 }], [0, 1], [recognized])
  expect(output.map(page => page.sourceIndex)).toEqual([null, null])
  expect(output[0]?.rotation).toBe(90)
  expect(output[0]?.contentObjects?.map(object => object.text)).toEqual(['你好世界', 'Invoice 001'])
  expect(output[0]?.contentObjects?.[0]?.bounds[0]).toBe(.1)
  expect(output[0]?.contentObjects?.[0]?.basisRotation).toBe(90)
  expect(output[1]?.contentObjects).toEqual([])
})


import { recognizedPdfLine } from '../../../examples/workbench/src/pdf-ocr-line.ts'

test('OCR respects exact bilingual line spacing and never copies text without corresponding word boxes', () => {
  const words = ['图', 'A', '，', 'USD', '4', '.', '25'].map((text, order) => ({
    text, order, line: 0, x: order / 10, y: .1, width: .07, height: .04, confidence: .95,
  }))
  const output = recognizedPdfLine('图A， USD  4.25\n', words)
  expect(output.map(span => span.text)).toEqual(['图A，', ' USD', '  4.25'])
  expect(output[0]?.width).toBeCloseTo(.27)
  expect(output[0]?.confidence).toBeUndefined()
  expect(output[1]?.confidence).toBe(.95)
  const page = { id: 'ocr', sourceIndex: 0, width: 640, height: 800, rotation: 0 } satisfies PdfPage
  const data = preparePdfOcrPage(output, 0, 0, { bytes: 0, spans: 0 })
  expect(editablePdfPagesFromOcr([page], [0], [data])[0]?.contentObjects?.[0]?.text).toBe('图A， USD  4.25')
  expect(recognizedPdfLine('图A， omitted USD 4.25', words)).toBe(words)
})
