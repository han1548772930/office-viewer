import { expect, test } from 'vitest'
import { insertPdfDivider, getPdfDividers } from '../src/api/pdf-divider.ts'
import type { FPdfPage } from '../src/api/pdf-facade.ts'
import { normalizeContentObject, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { hitContentObject } from '../src/components/pdf/pdf-content-interaction.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { PDF_COMMANDS, pdfUnitsFor } from '../src/api/pdf-facade.ts'
import { PDF_DIVIDER_DEFAULT_WIDTH, pdfDividerWidthOptions, pdfDividerWidthPatch, pdfDividerWidthValue } from '../src/features/pdf/pdf-divider-properties.ts'

test('PDF dividers use page points and replace style independently of geometry', () => {
  const objects: PdfContentObject[] = []
  let rejected = false
  const page: Pick<FPdfPage, 'getGeometry' | 'getContentObjects' | 'addContentObject' | 'updateContentObject' | 'moveContentObject' | 'removeContentObject'> = {
    getGeometry: () => ({ id: 'page', sourceIndex: null, width: 400, height: 600, rotation: 90 }),
    getContentObjects: () => objects,
    addContentObject(input, options) {
      const id = options?.id ?? `object-${objects.length + 1}`
      objects.splice(options?.index ?? objects.length, 0, { ...normalizeContentObject(input), id, basisRotation: 90 })
      return id
    },
    updateContentObject(id, patch) {
      if (rejected) return false
      const index = objects.findIndex(object => object.id === id), current = objects[index]!
      objects[index] = { ...current, ...normalizeContentObject({ ...current, ...patch }) }
      return true
    },
    moveContentObject: () => false,
    removeContentObject: id => objects.splice(objects.findIndex(object => object.id === id), 1).length === 1,
  }
  page.addContentObject({ kind: 'rectangle', bounds: [.5, .5, .6, .6] })
  const defaultDivider = insertPdfDivider(page)
  const defaults = defaultDivider.getTransform()
  expect(defaults.left).toBeCloseTo(339)
  expect(defaults.top).toBeCloseTo(36)
  expect(defaults.width).toBeCloseTo(9)
  expect(defaults.height).toBeCloseTo(328)
  defaultDivider.remove()
  const divider = insertPdfDivider(page, { id: 'heading-divider', index: 0, left: 60, top: 140, width: 180, height: 20 })
  expect(divider.getId()).toBe('heading-divider')
  expect(getPdfDividers(page).map(item => item.getId())).toEqual(['heading-divider'])
  expect(objects.map(object => object.kind)).toEqual(['divider', 'rectangle'])
  const geometry = divider.getTransform()
  expect(geometry.left).toBeCloseTo(60)
  expect(geometry.top).toBeCloseTo(140)
  expect(geometry.width).toBeCloseTo(180)
  expect(geometry.height).toBeCloseTo(20)
  const dash = [4, 2]
  divider.setStroke({ width: 2, color: '#36f', dash, opacity: .5, dashPhase: 1, lineCap: 'round' })
  dash[0] = 50
  const previous = divider.getStroke()
  expect(previous).toMatchObject({ width: 2, color: [.2, .4, 1], dash: [4, 2], opacity: .5, lineCap: 'round' })
  expect(divider.getTransform()).toEqual(geometry)
  divider.setStroke({ width: 3 })
  expect(divider.getStroke()).toMatchObject({ width: 3, dash: [], opacity: 1, lineCap: 'butt' })
  expect(previous.dash).toEqual([4, 2])
  expect(() => divider.setStroke({ dash: [0, 0] })).toThrow(/dash/)
  rejected = true
  expect(() => divider.setStroke({ width: 10 })).toThrow(/not accepted/)
  divider.remove()
  expect(() => divider.getStroke()).toThrow(/no longer exists/)
})

test('PDF divider hit follows the vector centerline in the rotated viewport', () => {
  const divider: PdfContentObject = {
    ...normalizeContentObject({ kind: 'divider', bounds: [.35, .2, .45, .6] }), basisRotation: 0, id: 'divider',
  }
  expect(hitContentObject([divider], { x: .4, y: .3 }, 400, 600, 90)?.id).toBe('divider')
  expect(hitContentObject([divider], { x: .44, y: .3 }, 400, 600, 90)).toBeUndefined()
})

test('divider inspector converts fixed CSS pixel presets into PDF points and preserves custom widths', () => {
  expect(PDF_DIVIDER_DEFAULT_WIDTH).toBe(.75)
  expect(pdfDividerWidthOptions(.75)).toEqual([{ value: 'none', label: '—' },
    ...[.5, 1, 1.5, 2, 3].map(value => ({ value: String(value), label: `${value} px` }))])
  expect(pdfDividerWidthOptions(1.234).at(-1)).toEqual({ value: String(1.234 / .75), label: '1.645 px' })
  expect(pdfDividerWidthValue(1.125, true)).toBe('1.5')
  expect(pdfDividerWidthValue(1.125, false)).toBe('none')
  expect(pdfDividerWidthPatch(true, '2')).toEqual({ lineWidth: 1.5 })
  expect(pdfDividerWidthPatch(true, 'none')).toEqual({ stroke: null })
  expect(pdfDividerWidthPatch(false, '1')).toMatchObject({ lineWidth: .75, stroke: [205 / 255, 208 / 255, 216 / 255],
    dividerStyle: { dash: [], opacity: 1, lineCap: 'butt', lineJoin: 'miter' } })
  for (const value of ['', 'invalid', '0', '-1', 'Infinity', '97']) expect(() => pdfDividerWidthPatch(true, value)).toThrow(/width/)
})

test('removing a divider stroke keeps its identity and geometry in one reversible content history', context => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create({ width: 400, height: 600 })
  context.onTestFinished(() => studio.dispose())
  const page = pdf.getPageByIndex(0)!, divider = page.insertDivider({ left: 60, top: 140, width: 180, height: 20 })
  divider.setStroke({ width: 2, color: '#36f', dash: [4, 2], opacity: .5 })
  const before = pdf.getPages(), revision = pdf.getRevision(), geometry = divider.getTransform(), stroke = divider.getStroke()
  divider.setStroke({ ...stroke, enabled: false })
  expect(pdf.getRevision()).toBe(revision + 1)
  expect(divider.getData().stroke).toBeNull()
  expect(divider.getStroke()).toMatchObject({ enabled: false, width: 2, dash: [4, 2], opacity: .5 })
  expect(divider.getTransform()).toEqual(geometry)
  expect(page.getDividers().map(item => item.getId())).toEqual([divider.getId()])
  expect(pdf.undo()).toBe(true)
  expect(pdf.getPages()).toBe(before)
  expect(divider.getStroke()).toEqual(stroke)
  expect(pdf.redo()).toBe(true)
  expect(divider.getData().stroke).toBeNull()
  const hiddenRevision = pdf.getRevision()
  divider.setStroke({ ...divider.getStroke(), enabled: false })
  expect(pdf.getRevision()).toBe(hiddenRevision)
  divider.setStroke({ width: 1.5 })
  expect(divider.getData().stroke).not.toBeNull()
  expect(divider.getStroke()).toMatchObject({ width: 1.5, dash: [], opacity: 1 })
  expect(divider.getTransform()).toEqual(geometry)
})

test('divider stroke updates retain command veto, edit permission and command lock boundaries', context => {
  const studio = new OfficeStudio(), units = pdfUnitsFor(studio), pdf = units.create(), page = pdf.getPageByIndex(0)!
  context.onTestFinished(() => studio.dispose())
  const divider = page.insertDivider(), before = pdf.getPages(), revision = pdf.getRevision()
  const permission = units.providePermission(pdf.getId(), ({ action }) => action !== 'edit')
  expect(() => divider.setStroke({ enabled: false })).toThrow(/permission/i)
  expect(pdf.getPages()).toBe(before)
  permission.dispose()
  const veto = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === PDF_COMMANDS.updateContentObject) event.cancel = true })
  expect(() => divider.setStroke({ enabled: false })).toThrow(/not accepted/)
  expect(pdf.getPages()).toBe(before)
  veto.dispose()
  const lock = studio.acquireCommandLock([PDF_COMMANDS.updateContentObject], { id: 'hold-divider', message: 'Hold divider' }, { unitId: pdf.getId() })
  expect(() => divider.setStroke({ enabled: false })).toThrow(/Hold divider/)
  expect(pdf.getPages()).toBe(before)
  expect(pdf.getRevision()).toBe(revision)
  lock.dispose()
})
