import assert from 'node:assert/strict'
import { test } from 'vitest'
import { compileDocumentMath } from '../src/features/document/latex/latex-mathjax.ts'
import { layoutLatexFormula } from '../src/features/document/latex/latex-layout.ts'
import { createLatexFormulaRun, getLatexFormula, updateLatexFormula } from '../src/features/document/latex/latex-formula.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createRun } from '../src/features/document/model/document-model.ts'
import { prepareDocumentMathExportSources } from '../src/features/document/latex/latex-math-export.ts'
import { EMPTY_SECTION_HEADER_FOOTER } from '../src/features/document/services/section-header-footer.ts'

const samples = [
  ['aligned equations', String.raw`\begin{aligned}a&=b+c\\d&=\frac{1}{2}\end{aligned}`, 'mtable'],
  ['cases', String.raw`f(x)=\begin{cases}x^2&x>0\\0&x\leq0\end{cases}`, 'mtable'],
  ['binomial', String.raw`\binom{n}{k}=\frac{n!}{k!(n-k)!}`, 'mfrac'],
  ['under/over', String.raw`\underbrace{a+b}_{n}+\overset{!}{=}`, 'munder'],
  ['chemical formula', String.raw`\ce{2H2 + O2 -> 2H2O}`, 'msub'],
  ['enclosure', String.raw`\enclose{circle}{x+1}`, 'menclose'],
  ['matrix and stretchy delimiters', String.raw`\left\langle\begin{matrix}a&b\\c&d\end{matrix}\right\rangle`, 'mtable'],
  ['local macros', String.raw`\newcommand{\vect}[1]{\boldsymbol{#1}}\vect{x}`, 'mi'],
]
for (const [label, source, tag] of samples) test(`MathJax: ${label} has editable MathML and retained vectors`, () => {
  const value = compileDocumentMath(source, true)
  assert.ok(value.mathml.includes(`<${tag}`))
  assert.ok(value.paints.length)
  assert.ok(value.width > 0 && value.height > 0 && Number.isFinite(value.baseline))
  for (const paint of value.paints) {
    assert.ok(paint.matrix.every(Number.isFinite))
    if (paint.kind === 'path') assert.ok(paint.path.length)
  }
})

test('TeX scope does not leak macros between equations or cached revisions', () => {
  compileDocumentMath(String.raw`\def\localOfficeMacro{a+b}\localOfficeMacro`)
  assert.throws(() => compileDocumentMath(String.raw`\localOfficeMacro`), /Undefined|未定义|undefined/i)
})

test('display and inline geometry are distinct; scale preserves mathematical metrics', () => {
  const source = String.raw`\sum_{i=1}^{n}x_i`, inline = layoutLatexFormula(source), block = layoutLatexFormula(source, { display: true }), large = layoutLatexFormula(source, { fontSize: 32 })
  assert.equal(large.width, inline.width * 2)
  assert.equal(large.height, inline.height * 2)
  assert.ok(block.math.vector.mathml.includes('display="block"'))
  assert.ok(block.height > inline.height)
})

test('invalid TeX, dynamic loading and oversized sources reject without a partial formula', () => {
  for (const source of [String.raw`\unknownOfficeCommand{x}`, String.raw`\frac{a}{`, String.raw`\require{untrusted}`]) assert.throws(() => compileDocumentMath(source))
  assert.throws(() => compileDocumentMath('x'.repeat(65_537)), /预算/)
})

test('editing a formula replaces the exact source/mode proof and retains identity', () => {
  const run = createLatexFormulaRun(String.raw`\frac{a}{b}`), paragraph = createParagraph(), model = createBlankDocument()
  paragraph.runs = [run]; model.blocks = [paragraph]
  const before = getLatexFormula(run)
  assert.equal(before.mathml.source, before.latex)
  assert.equal(updateLatexFormula(model, run.id, String.raw`\binom{n}{k}`), true)
  const after = getLatexFormula(paragraph.runs[0])
  assert.equal(paragraph.runs[0].id, run.id)
  assert.equal(after.mathml.source, after.latex)
  assert.notEqual(after.mathml.xml, before.mathml.xml)
})

test('detached export rebuilds stale MathML across body and dormant stored story owners', () => {
  const model = createBlankDocument(), body = createParagraph(), dormant = createParagraph(), note = createParagraph()
  body.runs = [createLatexFormulaRun('a')]; dormant.runs = [createLatexFormulaRun('b')]; note.runs = [createLatexFormulaRun('c')]
  body.runs[0].metadata.latexFormula.mathml.source = 'stale'
  model.blocks = [body]
  model.sectionHeaderFooters = { first: { ...structuredClone(EMPTY_SECTION_HEADER_FOOTER), linkToPrevious: true,
    storyContent: { header: { runs: [], paragraphs: [], blocks: [dormant] } } } }
  model.footnotes = { n: { id: 'n', text: '', referenceBlockId: body.id, referenceRunId: body.runs[0].id,
    content: { runs: [], paragraphs: [], blocks: [note] } } }
  prepareDocumentMathExportSources(model)
  for (const run of [body.runs[0], dormant.runs[0], note.runs[0]]) {
    const formula = getLatexFormula(run)
    assert.equal(formula.mathml.source, formula.latex)
    assert.ok(formula.mathml.xml.includes('<math'))
  }
  assert.equal(createRun('ordinary').metadata?.latexFormula, undefined)
})
