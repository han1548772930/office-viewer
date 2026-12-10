import { expect, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { PDF_COMMANDS, pdfUnitsFor } from '../src/api/pdf-facade.ts'
import { normalizeContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { normalizePdfStructuredContent, type PdfParagraphContent } from '../src/features/pdf/pdf-structured-content.ts'
import { formatPdfStructuredText, readPdfTextFormatting } from '../src/features/pdf/pdf-text-formatting.ts'
import { pdfFormattingPatch, pdfObjectFormatting } from '../src/features/pdf/pdf-object-formatting.ts'

// Drafts for the unified validation phase. They exercise the shared command
// and authored model; native layout and real files have separate fixtures.
test('spacing preserves omission, zero and finite source values beyond inspector input bounds', () => {
  const input = { kind: 'text' as const, bounds: [0, 0, 1, 1] as const, text: 'AB' }
  expect(normalizeContentObject(input)).not.toHaveProperty('horizontalScale')
  expect(normalizeContentObject(input)).not.toHaveProperty('charSpacing')
  for (const horizontalScale of [0, -75, 5, 100, 450]) {
    expect(normalizeContentObject({ ...input, horizontalScale, charSpacing: -2.25 })).toMatchObject({ horizontalScale, charSpacing: -2.25 })
  }
  for (const field of ['horizontalScale', 'charSpacing'] as const) for (const value of [NaN, Infinity, -Infinity, null, '125', {}]) {
    expect(() => normalizeContentObject({ ...input, [field]: value } as never)).toThrow()
    expect(() => normalizePdfStructuredContent({ kind: 'paragraph', blocks: [{ id: 'p', text: 'AB', textStyle: { [field]: value } }] } as never)).toThrow()
  }
})

test('runs inherit spacing independently and mixed values remain unset until the shared formatter applies a patch', () => {
  const body: PdfParagraphContent = { kind: 'paragraph', blocks: [{ id: 'p', text: 'AB', textStyle: { horizontalScale: 15, charSpacing: 10 }, textRuns: [
    { start: 0, end: 1, textStyle: { horizontalScale: 75, charSpacing: 0 } }, { start: 1, end: 2 },
  ] }] }
  const object = { ...normalizeContentObject({ kind: 'paragraph', bounds: [0, 0, 1, 1], body, horizontalScale: 125, charSpacing: 2.5 }), id: 'o', basisRotation: 0 as const }
  expect(readPdfTextFormatting(object, { recordId: 'p', start: 0, end: 1 })).toMatchObject({ horizontalScale: 75, charSpacing: 0 })
  expect(readPdfTextFormatting(object, { recordId: 'p', start: 1, end: 2 })).toMatchObject({ horizontalScale: 125, charSpacing: 2.5 })
  expect(readPdfTextFormatting(object)).toMatchObject({ horizontalScale: undefined, charSpacing: undefined })
  const changed = formatPdfStructuredText(body, { horizontalScale: 150, charSpacing: -1.25 })
  expect(readPdfTextFormatting({ ...object, body: changed })).toMatchObject({ horizontalScale: 150, charSpacing: -1.25 })
  const format = pdfObjectFormatting(object, { recordId: 'p', start: 0, end: 1 })!
  const target = { ...normalizeContentObject({ kind: 'text', bounds: [0, 0, 1, 1], text: 'Target' }), id: 'target', basisRotation: 0 as const }
  expect(pdfFormattingPatch(format, target)).toMatchObject({ horizontalScale: 75, charSpacing: 0 })
  expect(body.blocks[0]!.textRuns![0]!.textStyle).toEqual({ horizontalScale: 75, charSpacing: 0 })
})

test('Facade spacing updates use one history transaction, persist in public snapshots and obey veto and permission', async context => {
  const studio = new OfficeStudio(), units = pdfUnitsFor(studio), pdf = units.create({ width: 300, height: 400 })
  context.onTestFinished(() => studio.dispose())
  const page = pdf.getPageByIndex(0)!, box = page.insertTextBox({ id: 'spacing', text: 'AB', horizontalScale: 110, charSpacing: .5 })
  const before = pdf.getRevision()
  box.setTextStyle({ horizontalScale: 150, charSpacing: -1 }, { start: 0, end: 1 })
  expect(pdf.getRevision()).toBe(before + 1)
  expect(box.getTextRuns()).toMatchObject([{ horizontalScale: 150, charSpacing: -1 }, { horizontalScale: 110, charSpacing: .5 }])
  const snapshot = pdf.save()
  expect(pdf.undo()).toBe(true)
  expect(box.getTextRuns()).toMatchObject([{ horizontalScale: 110, charSpacing: .5 }])
  expect(pdf.redo()).toBe(true)
  expect(box.getTextRuns()[0]).toMatchObject({ horizontalScale: 150, charSpacing: -1 })
  const restored = await units.restore(snapshot, { id: 'spacing-restored', makeCurrent: false })
  expect(restored.getPageByIndex(0)!.getTextBoxes()[0]!.getTextRuns()).toEqual(box.getTextRuns())
  const acceptedRevision = pdf.getRevision()
  const veto = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === PDF_COMMANDS.updateContentObject) event.cancel = true })
  expect(() => box.setTextStyle({ horizontalScale: 200 })).toThrow(/not accepted/)
  veto.dispose()
  const denied = units.providePermission(pdf.getId(), ({ action }) => action !== 'edit')
  context.onTestFinished(() => denied.dispose())
  expect(() => box.setTextStyle({ charSpacing: 10 })).toThrow()
  expect(box.getTextRuns()[0]).toMatchObject({ horizontalScale: 150, charSpacing: -1 })
  expect(pdf.getRevision()).toBe(acceptedRevision)
})
