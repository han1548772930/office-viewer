import { describe, expect, it } from 'vitest'
import { normalizeContentObject, previewContentObjectTransform, visibleContentObjects, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'

describe('PDF transient object transform plans', () => {
  it('reuses structured bodies and unchanged objects and never changes author content', () => {
    const table: PdfContentObject = { ...normalizeContentObject({ kind: 'table', bounds: [.1, .2, .5, .6], body: {
      kind: 'table', rowCount: 1, columnCount: 1, cells: [{ id: 'cell', text: 'Keep author data' }], columnSizes: [100], rowSizes: [40], merges: [],
    } }), id: 'table', basisRotation: 0 }
    const other: PdfContentObject = { ...normalizeContentObject({ kind: 'ellipse', bounds: [.7, .7, .9, .9] }), id: 'other', basisRotation: 0 }
    const objects = Object.freeze([Object.freeze(table), Object.freeze(other)])
    const before = JSON.stringify(objects)
    const plan = previewContentObjectTransform({ rotation: 0 }, objects, { objectId: 'table', bounds: [.2, .3, .6, .7], angle: -37.5 })
    expect(plan[0]).toMatchObject({ bounds: [.2, .3, .6, .7], angle: 322.5, id: 'table', basisRotation: 0 })
    expect(plan[0]!.body).toBe(table.body)
    expect(plan[1]).toBe(other)
    expect(JSON.stringify(objects)).toBe(before)
    expect(Object.isFrozen(plan)).toBe(true)
    expect(Object.isFrozen(plan[0]!.bounds)).toBe(true)
  })

  it.each([0, 90, 180, 270] as const)('converts displayed bounds back to the authored page basis at rotation %s', rotation => {
    const object: PdfContentObject = { ...normalizeContentObject({ kind: 'rectangle', bounds: [.1, .2, .4, .6] }), id: 'object', basisRotation: 90 }
    const bounds = [.2, .3, .5, .7] as const
    const contentObjects = previewContentObjectTransform({ rotation }, [object], { objectId: 'object', bounds, angle: 63.25 })
    const page = { rotation, contentObjects } as PdfPage
    const visible = visibleContentObjects(page, [])[0]!
    visible.bounds.forEach((value, index) => expect(value).toBeCloseTo(bounds[index]!))
    expect(visible.angle).toBe(63.25)
    expect(object.bounds).toEqual([.1, .2, .4, .6])
  })

  it('rejects invalid geometry and missing identities with no partial plan', () => {
    const object: PdfContentObject = { ...normalizeContentObject({ kind: 'rectangle', bounds: [.1, .1, .4, .4] }), id: 'object', basisRotation: 0 }
    for (const bounds of [[.5, .1, .4, .3], [0, 0, 0, 1], [0, NaN, 1, 1], [0, 0, 1e7, 1]] as const) {
      expect(() => previewContentObjectTransform({ rotation: 0 }, [object], { objectId: 'object', bounds, angle: 0 })).toThrow()
    }
    expect(() => previewContentObjectTransform({ rotation: 0 }, [object], { objectId: 'missing', bounds: [0, 0, 1, 1], angle: 0 })).toThrow(/not found/)
    expect(() => previewContentObjectTransform({ rotation: 0 }, [object], { objectId: 'object', bounds: [0, 0, 1, 1], angle: Infinity })).toThrow()
    expect(object.bounds).toEqual([.1, .1, .4, .4])
    expect(object.angle).toBe(0)
  })

  it('preserves valid zero-width line geometry with the same model normalization rules', () => {
    const object: PdfContentObject = { ...normalizeContentObject({ kind: 'line', bounds: [.2, .2, .2, .6] }), id: 'line', basisRotation: 0 }
    const result = previewContentObjectTransform({ rotation: 0 }, [object], { objectId: 'line', bounds: [.3, .2, .3, .8], angle: 45 })
    expect(result[0]).toMatchObject({ bounds: [.3, .2, .3, .8], angle: 45 })
  })
})
