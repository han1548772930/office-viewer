import assert from 'node:assert/strict'
import { test, afterAll } from 'vitest'
import { createServer } from 'vite'
import { createBlankDocument } from '../src/domain/model.ts'
import { collapsedSelection } from '../src/features/document/model/document-model.ts'
import { insertLatexFormula } from '../src/features/document/latex/latex-formula.ts'

const vite = await createServer({ configFile: './vite.config.ts', server: { middlewareMode: true, hmr: false }, appType: 'custom' })
const { layoutDocument } = await vite.ssrLoadModule('/packages/office-studio/src/features/document/layout/document-layout.ts')
const { sceneFromDocument } = await vite.ssrLoadModule('/packages/office-studio/src/features/document/rendering/document-scene.ts')
afterAll(() => vite.close())

const measurer = { measure: (text, font) => text.length * (Number(/([\d.]+)px/.exec(font)?.[1] ?? 12) * 0.58) }

test('LaTeX author commands, layout and Canvas scene share the same equation bitmap owner', () => {
  const document = createBlankDocument()
  const target = document.blocks[0]
  insertLatexFormula(document, collapsedSelection({ blockId: target.id, offset: 0 }), 'x^2+\\frac{1}{y}')
  const layout = layoutDocument(document, measurer)
  const formulaGlyph = layout.lines.flatMap((line) => line.glyphs).find((glyph) => glyph.latex)
  assert.ok(formulaGlyph)
  assert.ok(formulaGlyph.width > measurer.measure('\uFFFC', formulaGlyph.font))
  assert.ok(formulaGlyph.latex.math.vector.paints.some((primitive) => primitive.kind === 'path'))

  const bitmap = { owner: 'formula-raster' }, requests = []
  const glyphRaster = { beginFrame() {}, getMath(vector, fontSize, color, scale) {
    requests.push({ vector, fontSize, color, scale })
    return { canvas: bitmap, bounds: { x: 0, y: -formulaGlyph.latex.baseline, width: formulaGlyph.latex.width, height: formulaGlyph.latex.height } }
  } }
  const scene = sceneFromDocument(document, layout, { width: 1200, height: 900, scrollLeft: 0, scrollTop: 0, zoom: 100 }, {
    selection: collapsedSelection({ blockId: target.id, offset: 0 }), focused: false, caretVisible: false, composing: false, images: new Map(),
    glyphRaster,
  })
  assert.equal(requests.length, 1)
  assert.equal(requests[0].vector, formulaGlyph.latex.math.vector)
  assert.equal(scene.commands.filter(command => command.kind === 'image' && command.source === bitmap).length, 1)
  assert.equal(scene.commands.some((command) => command.kind === 'text' && command.text === '\uFFFC'), false)
})
