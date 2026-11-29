// Deferred actual paragraph-kernel contracts. Synthetic metrics do not prove Word equivalence.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createParagraph, createRun } from '../src/features/document/model/document-model.ts'
import { captureDocumentCodeTabSource, documentCodeTabGrid } from '../src/features/document/code-blocks/document-code-tabs.ts'
import { measureDocumentParagraphLines } from '../src/features/document/layout/document-paragraph-layout.ts'

const code = { language: 'plain', showLineNumbers: false, tabSize: 4, wrap: false }
const measure = (text, font) => text.length * Number(font.match(/([\d.]+)px/)[1]) / 2
const measurer = { measure }
function paragraph(stops, text = 'i\tAB\tCD\tE') {
  const p = createParagraph(text, { fontFamily: 'Courier New', fontSize: 12 })
  p.metadata.source = { details: { style: { tabStops: stops }, sourceFormat: { version: 1, propertiesXml: '<w:pPr/>' } } }
  captureDocumentCodeTabSource(p, code, 450)
  return p
}
function fields(p, config = code, width = 800) {
  const lines = measureDocumentParagraphLines(p, undefined, width, measurer, undefined, config).lines
  return lines.flatMap((line, lineIndex) => {
    let x = lineIndex === 0 ? p.style.indentStart ?? 0 : p.style.indentStart ?? 0
    const glyphs = line.glyphs.map(glyph => { const result = { ...glyph, x }; x += glyph.width; return result })
    return glyphs.flatMap((glyph, index) => {
      if (glyph.text !== '\t') return []
      const following = []
      for (const next of glyphs.slice(index + 1)) { if (next.text === '\t') break; following.push(next) }
      const left = following[0]?.x ?? glyph.x + glyph.width, right = following.at(-1) ? following.at(-1).x + following.at(-1).width : left
      return [{ left, right, center: (left + right) / 2, tab: glyph, line: lineIndex }]
    })
  })
}

test('native right, center and left stops align the entire following field and retain one UTF-16 tab', () => {
  const p = paragraph([{ alignment: 'right', positionTwips: 1500 }, { alignment: 'center', positionTwips: 2400 }, { alignment: 'left', positionTwips: 3300 }])
  const result = fields(p)
  assert.equal(result[0].right, 100); assert.equal(result[1].center, 160); assert.equal(result[2].left, 220)
  for (const item of result) assert.equal(item.tab.end - item.tab.offset, 1)
  assert.equal(p.runs.map(run => run.text).join(''), 'i\tAB\tCD\tE')
})

test.each([['dot', 'dots', '.'], ['hyphen', 'dashes', '-'], ['underscore', 'underline', '_'], ['middleDot', 'middleDots', '·']])('native %s leaders fill only the tab advance', (native, leader, character) => {
  const p = paragraph([{ alignment: 'right', leader: native, positionTwips: 1500 }], 'i\tAB'), item = fields(p)[0]
  assert.equal(item.right, 100); assert.equal(item.tab.tab.leader, leader)
  assert.ok(item.tab.tab.leaderText.length > 0); assert.ok([...item.tab.tab.leaderText].every(value => value === character))
  assert.ok(item.tab.tab.leaderWidth <= item.tab.width + 1e-7)
  assert.equal(item.tab.text, '\t'); assert.equal(p.runs[0].text.includes(character.repeat(2)), false)
})

test('following mixed fonts determine the alignment anchor without changing the paragraph tab owner', () => {
  const p = paragraph([{ alignment: 'right', positionTwips: 1500 }], 'i\tAB')
  p.runs = [createRun('i\t', { fontFamily: 'Courier New', fontSize: 12 }), createRun('AB', { fontFamily: 'Arial', fontSize: 24 })]
  captureDocumentCodeTabSource(p, code, 450)
  const item = fields(p)[0]
  assert.equal(item.right, 100); assert.equal(item.right - item.left, 32)
  assert.match(item.tab.font, /16px Courier New/)
})

test('the native default grid resumes after the final aligned custom stop', () => {
  const p = paragraph([{ alignment: 'right', positionTwips: 1500 }], 'i\tAB\tC'), result = fields(p)
  assert.equal(result[0].right, 100); assert.equal(result[1].left, 120)
  assert.equal(result[1].tab.tab.leader, 'none')
})

test('native aligned stops are relative to the same paragraph origin when an indent exists', () => {
  const p = paragraph([{ alignment: 'center', positionTwips: 1500 }], 'i\tAB'); p.style.indentStart = 12
  assert.equal(fields(p)[0].center, 100)
})

test('soft wrapping moves a colliding aligned field to a new line with the same source stop', () => {
  const p = paragraph([{ alignment: 'right', positionTwips: 900 }], 'WWWWWW\tAB'), result = fields(p, { ...code, wrap: true }, 100)
  assert.equal(result[0].line, 1); assert.equal(result[0].right, 60)
})

test('list tabs and unknown leaders retain complete source and use the explicit unsupported fallback', () => {
  for (const stop of [{ alignment: 'num', positionTwips: 900 }, { alignment: 'right', leader: 'future', positionTwips: 900 }]) {
    const p = paragraph([stop]), before = structuredClone(p.metadata.source)
    assert.deepEqual(documentCodeTabGrid(p, 4, 32), { stepPx: 32 }); assert.deepEqual(p.metadata.source, before)
  }
})
