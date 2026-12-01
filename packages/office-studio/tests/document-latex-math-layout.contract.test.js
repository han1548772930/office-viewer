import assert from 'node:assert/strict'
import { test } from 'vitest'
import { LatexFormulaError, parseLatexFormula } from '../src/features/document/latex/latex-parser.ts'
import { layoutLatexFormula } from '../src/features/document/latex/latex-layout.ts'

// Deferred contracts. These use real MathJax glyph advances, not a fake
// character-count measure function or one Unicode glyph per TeX operator.
const size = 24
const layout = (source, display = true) => layoutLatexFormula(source, { fontSize: size, display })
const vector = source => layout(source).math.vector
function assertGeometry(rendered) {
  assert.ok(rendered.width > 0 && rendered.height > 0)
  assert.ok(Number.isFinite(rendered.baseline))
  assert.ok(rendered.math.vector.paints.length)
  for (const paint of rendered.math.vector.paints) {
    assert.ok(paint.matrix.every(Number.isFinite))
    for (const clip of paint.clips) assert.ok(clip.width >= 0 && clip.height >= 0 && clip.matrix.every(Number.isFinite))
  }
}

test('matrix cells retain rows, columns and distinct vector origins', () => {
  const value = vector('\\begin{matrix}a&b\\\\c&d\\end{matrix}')
  assert.equal((value.mathml.match(/<mtr>/g) ?? []).length, 2)
  assert.equal((value.mathml.match(/<mtd>/g) ?? []).length, 4)
  const origins = value.paints.filter(paint => paint.kind === 'path').map(paint => paint.matrix.slice(4).join(','))
  assert.equal(new Set(origins).size, 4)
})

test('ragged matrices and nested fractions keep every operand and delimiters', () => {
  const rendered = layout('\\begin{bmatrix}\\frac{a}{b}&c\\\\d\\end{bmatrix}')
  for (const operand of ['a', 'b', 'c', 'd']) assert.ok(rendered.math.vector.mathml.includes(`>${operand}<`))
  assert.ok(rendered.math.vector.mathml.match(/<mfrac(?:\s|>)/)); assertGeometry(rendered)
})

test('stretchy delimiters and invisible sides use real formula height', () => {
  const tall = layout('\\left(\\frac{a}{\\frac{b}{c}}\\right)'), small = layout('\\left(a\\right)')
  assert.ok(tall.height > small.height); assertGeometry(tall)
  const invisible = layout('\\left.\\frac{a}{b}\\right|')
  assert.ok(invisible.math.vector.mathml.includes('fence="true"')); assertGeometry(invisible)
})

test('indexed radicals retain a root index independently from the fraction', () => {
  const rendered = layout('\\sqrt[n]{\\frac{a}{b}}')
  assert.ok(rendered.math.vector.mathml.match(/<mroot(?:\s|>)/))
  assert.ok(rendered.math.vector.mathml.match(/<mfrac(?:\s|>)/)); assertGeometry(rendered)
})

test('large operator display limits occupy more vertical space than inline scripts', () => {
  const block = layout('\\sum_{i=1}^{n}a_i'), inline = layout('\\sum_{i=1}^{n}a_i', false)
  assert.ok(block.height > inline.height); assertGeometry(block); assertGeometry(inline)
})

test('integral bounds, roman differentials and explicit spaces retain semantic nodes', () => {
  const rendered = layout('\\int_{a}^{b}f(x)\\,\\mathrm{d}x')
  assert.match(rendered.math.vector.mathml, /(?:∫|&#x222b;|&#8747;)/i)
  assert.ok(rendered.math.vector.mathml.includes('<mspace')); assertGeometry(rendered)
})

test('limit and conditioned min/max keep complete lower ranges', () => {
  for (const operator of ['lim', 'min', 'max']) {
    const rendered = layout('\\' + operator + '_{x \\in S}f(x)')
    assert.ok(rendered.math.vector.mathml.match(/<munder(?:\s|>)/))
    assert.ok(rendered.math.vector.mathml.includes('>S<')); assertGeometry(rendered)
  }
})

test('overbrace annotations keep operands and mathematical overscript nesting', () => {
  const rendered = layout('\\overbrace{a+b+\\cdots+z}^{n}')
  assert.ok(rendered.math.vector.mathml.match(/<mover(?:\s|>)/))
  for (const operand of ['a', 'b', 'z', 'n']) assert.ok(rendered.math.vector.mathml.includes(`>${operand}<`))
  assertGeometry(rendered)
})

test('all catalog accent shapes preserve operands and finite vector geometry', () => {
  for (const accent of ['hat', 'bar', 'vec', 'dot', 'ddot', 'overline', 'underline', 'overbrace']) {
    const rendered = layout('\\' + accent + '{a+b}')
    assert.ok(rendered.math.vector.mathml.includes('>a<') && rendered.math.vector.mathml.includes('>b<'))
    assertGeometry(rendered)
  }
})

test('nested math font variants and text spaces remain represented in MathML', () => {
  const rendered = layout('\\mathbf{a+\\mathit{b}}+\\text{two words}')
  assert.ok(rendered.math.vector.mathml.includes('mathvariant="bold"'))
  assert.ok(rendered.math.vector.mathml.includes('two words')); assertGeometry(rendered)
})

test('legacy AST parser still reports source positions for its supported node representation', () => {
  for (const source of ['  \\right)', '  \\end{matrix}', '  \\left(a', '  \\begin{bmatrix}a\\end{pmatrix}']) {
    assert.throws(() => parseLatexFormula(source), error => error instanceof LatexFormulaError && error.offset === 2)
  }
  assert.equal(parseLatexFormula('\\&').value, '&')
})

test('source and legacy AST budgets reject oversized input with explicit errors', () => {
  assert.throws(() => layout('a'.repeat(65_537)), /预算/)
  assert.throws(() => parseLatexFormula('a'.repeat(16_385)), error => error instanceof LatexFormulaError && error.offset === 16_384)
  assert.throws(() => parseLatexFormula('{'.repeat(65) + 'a' + '}'.repeat(65)), /嵌套|层|深度|预算/)
})

test('invalid sizes reject and ordinary editor measures cannot override mathematical font metrics', () => {
  for (const fontSize of [0, -1, NaN, Infinity]) assert.throws(() => layoutLatexFormula('a', { fontSize }), RangeError)
  const rendered = layoutLatexFormula('a', { measure: () => { throw new Error('ordinary text measure was used') } })
  assertGeometry(rendered)
})

test('scaling a complex formula preserves vector authority and exact baseline ratios', () => {
  const source = '\\hat{a}+\\begin{pmatrix}b&c\\\\d&e\\end{pmatrix}'
  const base = layoutLatexFormula(source, { fontSize: 16 }), doubled = layoutLatexFormula(source, { fontSize: 32 })
  for (const key of ['width', 'height', 'baseline']) assert.equal(doubled[key], base[key] * 2)
  assert.equal(base.math.vector, doubled.math.vector)
})
