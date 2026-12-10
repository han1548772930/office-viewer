import { describe, expect, test } from 'vitest'
import { assertPdfControlData } from '../src/features/pdf/pdf-control-data.ts'

describe('PDF control input boundary', () => {
  test('accepts shared ordinary data but rejects cycles and non-finite values', () => {
    const shared = { value: 'PDF' }
    expect(() => assertPdfControlData({ first: shared, second: shared, empty: null, omitted: undefined })).not.toThrow()
    const cyclic: { next?: unknown } = {}
    cyclic.next = cyclic
    for (const input of [cyclic, NaN, Infinity, -Infinity, 1n, () => true]) expect(() => assertPdfControlData(input)).toThrow()
  })

  test('rejects getters, hidden fields, custom array prototypes and symbols before field reads', () => {
    let reads = 0
    const getter = Object.defineProperty({}, 'value', { enumerable: true, get: () => { reads++; return 'PDF' } })
    expect(() => assertPdfControlData(getter)).toThrow(/accessors/)
    expect(reads).toBe(0)
    expect(() => assertPdfControlData(Object.defineProperty({}, 'hidden', { value: true }))).toThrow(/hidden/)
    expect(() => assertPdfControlData({ [Symbol.iterator]: true })).toThrow(/plain/)
    expect(() => assertPdfControlData(Object.setPrototypeOf(['PDF'], { map: () => { reads++; return [] } }))).toThrow(/plain/)
    expect(reads).toBe(0)
  })

  test('counts UTF-8 keys, pairs and lone surrogates at the byte limit', () => {
    const limit = 16 * 1024 * 1024
    const pairs = '😀'.repeat(limit / 4)
    expect(() => assertPdfControlData(pairs)).not.toThrow()
    expect(() => assertPdfControlData(pairs + 'a')).toThrow(/byte budget/)
    expect(() => assertPdfControlData({ key: pairs })).toThrow(/byte budget/)
    const remainder = '中'.repeat(Math.floor(limit / 3))
    expect(() => assertPdfControlData(remainder + 'a')).not.toThrow()
    expect(() => assertPdfControlData(remainder + '\ud800')).toThrow(/byte budget/)
    expect(() => assertPdfControlData('a'.repeat(limit + 1))).toThrow(/byte budget/)
  })

  test('rejects deeply nested and overly wide inputs within the traversal budget', () => {
    let deep: unknown = null
    for (let at = 0; at < 129; at++) deep = { next: deep }
    expect(() => assertPdfControlData(deep)).toThrow(/structure budget/)
    expect(() => assertPdfControlData(Array.from({ length: 50_001 }, () => 0))).toThrow(/structure budget/)
  })
})
