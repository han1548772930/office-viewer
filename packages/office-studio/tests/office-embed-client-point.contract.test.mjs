import assert from 'node:assert/strict'
import { test } from 'vitest'
import { drawingAffineBounds, drawingAffinePoint, multiplyDrawingAffine } from '../src/domain/drawing-affine.ts'
import { officeEmbedClientFrame, officeEmbedPointInClientFrame } from '../src/features/embedding/office-embed-client-point.ts'

const close = (actual, expected) => assert.ok(Math.abs(actual - expected) < 1e-8, `${actual} differs from ${expected}`)
function roundtrip(matrix, size, positions) {
  const bounds = drawingAffineBounds({ ...size, matrix })
  const frame = officeEmbedClientFrame(bounds, size, { ...matrix, e: 0, f: 0 })
  for (const field of ['a', 'b', 'c', 'd', 'e', 'f']) close(frame.matrix[field], matrix[field])
  for (const position of positions) {
    const point = drawingAffinePoint(matrix, position.x, position.y)
    const local = officeEmbedPointInClientFrame(frame, point)
    close(local.x, position.x); close(local.y, position.y)
  }
}

test('an ordinary Canvas border box retains fractional coordinates and client scrolling offsets', () => {
  roundtrip({ a: 1, b: 0, c: 0, d: 1, e: -112.5, f: 38.75 }, { width: 380.25, height: 211.5 },
    [{ x: 0, y: 0 }, { x: 47.125, y: 73.5 }, { x: 380.25, y: 211.5 }])
})

test('parent zoom changes hit coordinates without changing child CSS geometry', () => {
  roundtrip({ a: 1.5, b: 0, c: 0, d: 1.5, e: 63, f: 111 }, { width: 420, height: 360 },
    [{ x: 0, y: 0 }, { x: 74, y: 58 }, { x: 420, y: 360 }])
})

test('a rotated embedding recovers the transformed top-left rather than the AABB top-left', () => {
  roundtrip({ a: 0, b: 2, c: -2, d: 0, e: 640, f: 24 }, { width: 420, height: 360 },
    [{ x: 0, y: 0 }, { x: 74, y: 58 }, { x: 420, y: 360 }])
})

test('nonuniform scale and shear preserve the local caret and opposite corners', () => {
  roundtrip({ a: 1.4, b: 0.3, c: -0.5, d: 0.8, e: -80, f: 31 }, { width: 480, height: 240 },
    [{ x: 0, y: 0 }, { x: 33, y: 61 }, { x: 480, y: 0 }, { x: 0, y: 240 }, { x: 480, y: 240 }])
})

test('nested embeddings compose parent and child linear transforms in the same order as their points', () => {
  const matrix = multiplyDrawingAffine({ a: 0.8, b: -0.2, c: 0.4, d: 1.3, e: 90, f: 50 },
    { a: 1.5, b: 0.1, c: -0.3, d: 0.9, e: 17, f: -43 })
  roundtrip(matrix, { width: 390, height: 280 }, [{ x: 11, y: 25 }, { x: 390, y: 280 }])
})

test('flipped frames retain their negative linear basis and reversible local selection', () => {
  roundtrip({ a: -1.25, b: 0, c: 0, d: -1.25, e: 720, f: 470 }, { width: 300, height: 250 },
    [{ x: 0, y: 0 }, { x: 55, y: 90 }, { x: 300, y: 250 }])
})

test('invalid or singular client transforms fail before publishing a guessed editor point', () => {
  const bounds = { left: 0, top: 0 }, size = { width: 100, height: 80 }
  assert.throws(() => officeEmbedClientFrame(bounds, size, { a: 1, b: 2, c: 2, d: 4, e: 0, f: 0 }), RangeError)
  assert.throws(() => officeEmbedClientFrame(bounds, size, { a: Infinity, b: 0, c: 0, d: 1, e: 0, f: 0 }), RangeError)
  assert.throws(() => officeEmbedClientFrame(bounds, { width: -1, height: 80 }, { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }), RangeError)
})
