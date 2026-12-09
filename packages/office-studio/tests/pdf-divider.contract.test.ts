import { expect, test } from 'vitest'
import { insertPdfDivider, getPdfDividers } from '../src/api/pdf-divider.ts'
import type { FPdfPage } from '../src/api/pdf-facade.ts'
import { normalizeContentObject, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { hitContentObject } from '../src/components/pdf/pdf-content-interaction.ts'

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
